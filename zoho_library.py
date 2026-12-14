"""Private GitHub-backed file library. Keep GitHub credentials only in secrets/env."""
import base64
import json
import re
from urllib.parse import quote
from pathlib import Path
import requests
from github_cache import (
    cached_collection, credential_key, request_lock, check_rate_limit,
    observe_response, GitHubRateLimitError,
)

BASE = 'https://api.github.com'


def slug(text):
    result = re.sub(r'[^a-z0-9]+', '-', text.casefold()).strip('-')
    return result[:90] or 'survey'


class Library:
    def __init__(self, repo, token):
        if not re.fullmatch(r'[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+', repo):
            raise ValueError('Repository must be owner/repository')
        if not token:
            raise ValueError('Missing GitHub token')
        self.repo = repo
        self.cache_key = credential_key(repo, token)
        self.cache_warnings = {}
        self.session = requests.Session()
        self.session.headers.update({'Authorization': f'Bearer {token}', 'Accept': 'application/vnd.github+json',
                                     'X-GitHub-Api-Version': '2022-11-28', 'User-Agent': 'workshop-evaluation-sync'})

    def _api(self, method, endpoint, *, timeout=75, **kwargs):
        with request_lock(self.repo):
            check_rate_limit(self.repo)
            response = self.session.request(
                method, f'{BASE}/repos/{self.repo}/{endpoint}',
                timeout=timeout, **kwargs
            )
            observe_response(self.repo, response)
            return response

    @staticmethod
    def _ensure_ok(response):
        if not response.ok:
            raise RuntimeError(f'GitHub {response.status_code}: {response.text[:350]}')

    def request(self, method, path, **kwargs):
        path = quote(path, safe='/')
        response = self._api(method, f'contents/{path}', **kwargs)
        if response.status_code == 404 and method.upper() == 'GET':
            return None
        self._ensure_ok(response)
        return response.json()

    def read(self, path):
        obj = self.request('GET', path)
        if obj is None:
            return None
        if isinstance(obj, list) or obj.get('type') != 'file':
            raise ValueError(f'Not a file: {path}')
        # For larger private files, request raw bytes from the official API
        # rather than sending the authentication header to a download host.
        if obj.get('encoding') == 'base64' and obj.get('content'):
            return base64.b64decode(obj['content'])
        if obj.get('size') == 0:
            return b''
        rr = self._api('GET', f'contents/{quote(path, safe="/")}', timeout=90,
                       headers={'Accept': 'application/vnd.github.raw+json'})
        self._ensure_ok(rr)
        return rr.content

    def directory_entries(self, directory):
        entries = self.request('GET', directory)
        if entries is None:
            return []
        if not isinstance(entries, list):
            raise ValueError(f'Not a directory: {directory}')
        if len(entries) < 1000:
            return entries
        # Contents API limits directories to 1,000 entries. Resolve the Git
        # tree SHA through its parent and enumerate that tree instead.
        parent, _, name = directory.rpartition('/')
        parent_entries = self.request('GET', parent) or []
        match = next((e for e in parent_entries
                      if e.get('name') == name and e.get('type') == 'dir'), None)
        if not match or not match.get('sha'):
            raise RuntimeError(f'Cannot enumerate large directory: {directory}')
        response = self._api('GET', f"git/trees/{quote(match['sha'], safe='')}")
        self._ensure_ok(response)
        tree = response.json()
        if tree.get('truncated'):
            raise RuntimeError(f'GitHub truncated the tree for {directory}; refusing an incomplete scan.')
        return [dict(name=e['path'], path=f"{directory}/{e['path']}",
                     sha=e.get('sha'), type={'tree':'dir','blob':'file'}.get(e.get('type'),'other'))
                for e in tree.get('tree', [])]

    def dispatch_workflow(self, request_id, workflow='zoho-export.yml', ref='main'):
        # Instantiate Library with ACTIONS_TOKEN for this operation; the same
        # repository-wide throttle protects both application credentials.
        response = self._api(
            'POST', f'actions/workflows/{quote(workflow, safe="")}/dispatches', timeout=25,
            json={'ref': ref, 'inputs': {'request_id': request_id}}
        )
        if response.status_code != 204:
            raise RuntimeError(f'GitHub workflow dispatch {response.status_code}: {response.text[:300]}')

    def write(self, path, data, message):
        old = self.request('GET', path)
        body = {'message': message, 'content': base64.b64encode(data).decode('ascii')}
        if old and old.get('sha'):
            body['sha'] = old['sha']
        return self.request('PUT', path, json=body)

    def list_projects(self, *, force=False):
        def parse(entry):
            raw = self.read(f"{entry['path']}/manifest.json")
            if not raw:
                return None
            manifest = json.loads(raw)
            if not isinstance(manifest, dict) or not all(isinstance(manifest.get(k), str) and manifest[k]
                       for k in ('project', 'pdf', 'excel')):
                return None
            manifest['folder'] = entry['path']
            return manifest

        return cached_collection(
            self, 'projects', 'zoho_exports',
            lambda entry: entry.get('type') == 'dir', parse,
            lambda item: item['project'].casefold(),
            ttl=600, cooldown=60, force=force, max_new=100,
        )

    def save_project(self, project, pdf_path, excel_path):
        s = slug(project)
        root = f'zoho_exports/{s}'
        pdf, excel = Path(pdf_path), Path(excel_path)
        if pdf.suffix.lower() != '.pdf' or excel.suffix.lower() not in ('.xlsx', '.xlsm'):
            raise ValueError('Expected one PDF and one XLSX/XLSM file')
        if pdf.stat().st_size > 95_000_000 or excel.stat().st_size > 95_000_000:
            raise ValueError('A file exceeds the 100 MB GitHub file limit.')
        self.write(f'{root}/survey_report.pdf', pdf.read_bytes(), f'Update PDF for {project}')
        self.write(f'{root}/survey_responses.xlsx', excel.read_bytes(), f'Update responses for {project}')
        manifest = {'project': project, 'pdf': 'survey_report.pdf', 'excel': 'survey_responses.xlsx'}
        self.write(f'{root}/manifest.json', json.dumps(manifest, ensure_ascii=False, indent=2).encode(), f'Index {project}')
        return manifest

    def load_project(self, manifest):
        root = manifest['folder']
        return self.read(f"{root}/{manifest['pdf']}"), self.read(f"{root}/{manifest['excel']}")
