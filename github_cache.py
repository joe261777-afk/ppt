"""Process-wide, credential-scoped metadata cache and GitHub rate-limit guard.

No secrets or survey contents are written to disk. Cached records contain only
project manifests and request metadata. A new process starts with a cold cache.
"""
import copy
import hashlib
import threading
import time
from dataclasses import dataclass, field
from datetime import datetime, timezone
from email.utils import parsedate_to_datetime


class GitHubRateLimitError(RuntimeError):
    def __init__(self, reset_at, reason='GitHub API rate limit'):
        self.reset_at = reset_at
        stamp = datetime.fromtimestamp(reset_at, timezone.utc).strftime('%Y-%m-%d %H:%M:%S UTC')
        super().__init__(f'{reason}. API requests paused until {stamp}.')


_guard_lock = threading.RLock()
_repo_locks = {}
_blocked_until = {}
_cache_lock = threading.RLock()
_collections = {}


def credential_key(repo, token):
    return (repo.casefold(), hashlib.sha256(token.encode('utf-8')).hexdigest())


def request_lock(repo):
    # Serialize requests for this repository within one process. The lock covers
    # both checking the cooldown and observing a response, preventing a stampede.
    with _guard_lock:
        return _repo_locks.setdefault(repo.casefold(), threading.RLock())


def check_rate_limit(repo):
    with _guard_lock:
        limit = _blocked_until.get(repo.casefold(), 0)
    if limit > time.time():
        raise GitHubRateLimitError(limit)


def _number(value):
    try:
        return float(value)
    except (ValueError, TypeError):
        return None


def _retry_until(value, now):
    seconds = _number(value)
    if seconds is not None:
        return now + max(0, seconds)
    try:
        return parsedate_to_datetime(value).timestamp()
    except (TypeError, ValueError, OverflowError):
        return None


def observe_response(repo, response):
    """Recognize primary and secondary throttling, not normal permission errors.

    Honor reset and Retry-After headers. A successful final response is returned
    to the caller, but its exhausted quota blocks subsequent network requests.
    """
    now = time.time()
    h = response.headers
    remaining = h.get('X-RateLimit-Remaining')
    exhausted = remaining is not None and _number(remaining) == 0
    error = response.status_code in (403, 429)
    msg = response.text[:2000].casefold() if error else ''
    throttled = error and (response.status_code == 429 or exhausted or
                           h.get('Retry-After') is not None or
                           'rate limit' in msg or 'abuse detection' in msg)
    if not (exhausted or throttled):
        return
    candidates = [now + 2]
    primary = exhausted or (throttled and 'api rate limit exceeded' in msg and 'secondary' not in msg)
    if primary:
        reset = _number(h.get('X-RateLimit-Reset'))
        candidates.append(reset + 2 if reset and reset > now else now + 3600)
    if throttled:
        retry = _retry_until(h.get('Retry-After'), now)
        if retry is not None:
            candidates.append(retry + 2)
        elif not primary:
            # GitHub recommends at least a minute for secondary throttling
            # without an explicit Retry-After or exhausted primary quota.
            candidates.append(now + 62)
    until = max(candidates)
    with _guard_lock:
        key = repo.casefold()
        until = max(until, _blocked_until.get(key, 0))
        _blocked_until[key] = until
    if throttled:
        raise GitHubRateLimitError(until)


@dataclass
class _Collection:
    lock: object = field(default_factory=threading.RLock)
    records: dict = field(default_factory=dict)  # path -> (git SHA, parsed value or None)
    snapshot: object = None
    complete: bool = False
    last_attempt: float = float('-inf')
    last_success: float = float('-inf')
    warning: str = ''
    error: object = None


def _state(key):
    with _cache_lock:
        return _collections.setdefault(key, _Collection())


def cached_collection(library, name, directory, select, parse, sort_key, *,
                      reverse=False, ttl=600, cooldown=60, force=False,
                      allow_stale=True, max_new=100):
    """Return cached metadata, downloading only paths whose Git SHA changed.

    On cold start, UI scans are capped at max_new records per refresh. Existing
    rows remain available if the refresh fails. Worker callers set allow_stale
    False and max_new None to avoid processing a partial or stale queue.
    """
    state = _state((library.cache_key, name))
    with state.lock:
        now = time.monotonic()
        fresh = (state.complete and state.snapshot is not None and
                 now - state.last_success < ttl)
        throttled = now - state.last_attempt < cooldown
        if allow_stale and ((fresh and not force) or throttled):
            if state.snapshot is None:
                raise state.error or RuntimeError('Metadata refresh is temporarily on cooldown.')
            library.cache_warnings[name] = state.warning
            return copy.deepcopy(state.snapshot)
        state.last_attempt = now
        try:
            entries = library.directory_entries(directory)
            targets = {row['path']: row for row in entries if select(row)}
            # Deleted files are never returned from a successfully scanned tree.
            state.records = {p: r for p, r in state.records.items() if p in targets}
            processed = 0
            missing = False
            for path, row in targets.items():
                sha = row.get('sha')
                previous = state.records.get(path)
                if sha and previous is not None and previous[0] == sha:
                    continue
                if max_new is not None and processed >= max_new:
                    missing = True
                    continue
                try:
                    value = parse(row)
                except (ValueError, TypeError, KeyError):
                    value = None
                state.records[path] = (sha, value)
                processed += 1
            current = [value for path, (sha, value) in state.records.items()
                       if value is not None and path in targets and
                       (not targets[path].get('sha') or sha == targets[path].get('sha'))]
            state.snapshot = sorted(current, key=sort_key, reverse=reverse)
            state.complete = not missing
            state.last_success = time.monotonic()
            state.error = None
            state.warning = ('Initial metadata refresh is incomplete. More records will load '
                             'on a later refresh (at least 60 seconds apart).') if missing else ''
        except Exception as exc:
            state.complete = False
            state.error = exc
            state.warning = f'Using last available metadata; refresh failed: {exc}'
            if not allow_stale:
                raise
            if state.snapshot is None:
                partial = [value for _, value in state.records.values() if value is not None]
                if not partial:
                    raise
                state.snapshot = sorted(partial, key=sort_key, reverse=reverse)
                state.warning = f'Only part of the metadata is available; refresh failed: {exc}'
        library.cache_warnings[name] = state.warning
        return copy.deepcopy(state.snapshot)
