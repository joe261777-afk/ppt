"""Windows background worker for Zoho Survey exports and GitHub Project Library.

- Preserve verified PDF/XLSX exports in the request-specific local cache.
- Retry GitHub uploads independently from Zoho exports.
- Recover stale processing requests and support explicit retries.
- On a self-hosted Windows runner, opt in to the signed-in local Chromium profile
  using ZOHO_AUTH_MODE=local-profile. No exported session secret is needed in that mode.
"""
import argparse
import json
import logging
import os
import re
import shutil
import time
from datetime import datetime, timezone, timedelta
from pathlib import Path
from urllib.parse import urlparse

import requests
from playwright.sync_api import sync_playwright

from zoho_library import Library
from zoho_name_lookup import find_survey_by_name, normalize, survey_id
from sync_queue import (
    get_request, list_requests, update_request, valid_url
)
from zoho_sync import (
    ALLOWED_HOSTS, open_zoho_safely, zoho_route_error, goto_survey,
    ensure_summary, export_with_retry, get_export_files
)

CONFIG_DIR = Path(os.environ.get('APPDATA', str(Path.home()))) / 'WorkshopEvaluationSync'
CONFIG = CONFIG_DIR / 'config.json'
LOG = CONFIG_DIR / 'worker.log'
SERVICE = 'WorkshopEvaluationSync_GitHub'
DOWNLOADS_DIR = CONFIG_DIR / 'downloads'
UPLOAD_ATTEMPTS = 5
STALE_PROCESSING_MINUTES = 5


def get_credentials():
    # GitHub Actions supplies short-lived repository credentials through env vars.
    # Local Windows installs continue to use Windows Credential Manager.
    env_repo = os.environ.get('PROJECT_LIBRARY_REPO', '').strip()
    env_token = os.environ.get('GITHUB_TOKEN', '').strip()
    if env_repo and env_token:
        return {'repo': env_repo}, env_token

    import keyring
    cfg = json.loads(CONFIG.read_text(encoding='utf-8'))
    token = keyring.get_password(SERVICE, cfg['repo'])
    if not token:
        raise ValueError(
            'No GitHub token saved in Windows Credential Manager. Run setup_sync.py.'
        )
    return cfg, token


def verify_survey_identity(page, project, requested_url=''):
    """Prevent wrong-survey exports; prefer the numeric survey ID in a supplied URL."""
    def survey_id(url):
        match = re.search(r'/survey/(\d+)(?:/|$)', urlparse(url).fragment)
        return match.group(1) if match else None

    current_id = survey_id(page.url)
    requested_id = survey_id(requested_url) if requested_url else None
    if requested_url:
        if not requested_id:
            raise RuntimeError(
                'Requested URL does not contain a Zoho survey ID. '
                'Paste its dashboard URL from Zoho.'
            )
        if current_id != requested_id:
            raise RuntimeError(
                'Survey ID mismatch: opened page is not the requested Zoho survey. '
                'Refusing export.'
            )
        return True

    def normalized(text):
        return ' '.join(re.findall(r'[\w]+', str(text).casefold(), flags=re.UNICODE))

    text = normalized(page.locator('body').inner_text(timeout=12000) or '')
    full_title = normalized(project)
    chunks = [
        normalized(x) for x in re.split(r'\s+[-–]\s+', project) if x.strip()
    ]
    meaningful_chunks = [x for x in chunks if len(x) >= 20]
    expected_parts = ([full_title] if len(full_title) >= 25 else []) + meaningful_chunks
    if not current_id or not expected_parts or not any(part in text for part in expected_parts):
        raise RuntimeError(
            'Could not safely verify the survey title. Enter the exact Zoho survey '
            'dashboard URL in the Streamlit refresh form and submit a new request. '
            'The helper verifies its numeric survey ID before exporting.'
        )
    return True


def request_download_folder(request_id):
    if not re.fullmatch(r'[a-f0-9]{32}', str(request_id or '')):
        raise ValueError('Invalid request ID for local download cache.')
    folder = DOWNLOADS_DIR / request_id
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def is_valid_pdf(path):
    try:
        path = Path(path)
        return path.is_file() and path.stat().st_size > 100 and path.open('rb').read(4) == b'%PDF'
    except OSError:
        return False


def is_valid_excel(path):
    try:
        path = Path(path)
        return path.is_file() and path.stat().st_size > 100 and path.open('rb').read(2) == b'PK'
    except OSError:
        return False


def cached_exports(folder):
    """Return only the deterministic, request-specific cache files."""
    pdf = folder / 'survey_report.pdf'
    excel = folder / 'survey_responses.xlsx'
    return (
        pdf if is_valid_pdf(pdf) else None,
        excel if is_valid_excel(excel) else None
    )


def adopt_legacy_downloads(request_id, source_folder):
    """Adopt files captured by an older worker's random-UUID download folder."""
    source_folder = Path(source_folder).expanduser().resolve()
    if not source_folder.is_dir():
        raise ValueError(f'Legacy download folder does not exist: {source_folder}')

    pdf_candidates = [p for p in source_folder.rglob('*.pdf') if is_valid_pdf(p)]
    excel_candidates = [
        p for p in source_folder.rglob('*.xlsx') if is_valid_excel(p)
    ]
    if not pdf_candidates or not excel_candidates:
        raise RuntimeError(
            'The selected legacy folder must contain at least one valid PDF and one valid XLSX.'
        )

    pdf_source = max(pdf_candidates, key=lambda p: p.stat().st_mtime)
    excel_source = max(excel_candidates, key=lambda p: p.stat().st_mtime)
    destination = request_download_folder(request_id)
    pdf = persist_export(
        pdf_source, destination / 'survey_report.pdf', is_valid_pdf
    )
    excel = persist_export(
        excel_source, destination / 'survey_responses.xlsx', is_valid_excel
    )
    print('Adopted existing local exports; Zoho will not be opened:', flush=True)
    print('  PDF:  ', pdf, flush=True)
    print('  Excel:', excel, flush=True)
    return pdf, excel


def persist_export(source, destination, validator):
    """Copy a verified download into its stable request-specific cache location."""
    source = Path(source)
    destination = Path(destination)
    if not validator(source):
        raise RuntimeError(f'Download did not pass file validation: {source.name}')
    if source.resolve() != destination.resolve():
        temp = destination.with_suffix(destination.suffix + '.tmp')
        shutil.copy2(source, temp)
        if not validator(temp):
            temp.unlink(missing_ok=True)
            raise RuntimeError(f'Cached file failed validation: {destination.name}')
        temp.replace(destination)
    return destination


def uses_local_profile():
    return os.environ.get('ZOHO_AUTH_MODE', '').strip().lower() == 'local-profile'


def open_browser_context(pw):
    """Use the same persistent profile as zoho_login.py when explicitly selected.

    Do not silently fall back to an expired secret or a blank profile in local mode.
    The legacy secret-based mode remains available for older workflows.
    """
    cloud_mode = os.environ.get('GITHUB_ACTIONS', '').lower() == 'true'
    mode = os.environ.get('ZOHO_AUTH_MODE', '').strip().lower()
    if mode not in ('', 'local-profile', 'storage-state'):
        raise RuntimeError('Invalid ZOHO_AUTH_MODE; use local-profile or storage-state.')
    if mode == 'local-profile':
        if cloud_mode and (os.name != 'nt' or os.environ.get('RUNNER_ENVIRONMENT', '') != 'self-hosted'):
            raise RuntimeError('Local-profile authentication requires a self-hosted Windows runner.')
        profile = CONFIG_DIR / 'chromium_profile'
        if not profile.is_dir() or not (profile / 'Local State').is_file():
            raise RuntimeError('Zoho login required: local Chromium profile is missing. Run Sign_In_Zoho_Once.bat as the same Windows user and close it before retrying.')
        try:
            context = pw.chromium.launch_persistent_context(
                user_data_dir=str(profile), headless=False, accept_downloads=True,
                viewport={'width': 1500, 'height': 950}
            )
        except Exception as exc:
            raise RuntimeError('Could not open the local Chromium profile. Close the Zoho sign-in window and stop the old AutoSync helper before retrying. ' + str(exc)) from exc
        print('Using the signed-in local Windows Chromium profile (persistent authentication).', flush=True)
        return None, context

    state_json = os.environ.get('ZOHO_STORAGE_STATE_JSON', '').strip()
    if state_json:
        try:
            state_data = json.loads(state_json)
            if not isinstance(state_data, dict) or 'cookies' not in state_data:
                raise ValueError('The JSON does not look like a Playwright storage-state file.')
        except (json.JSONDecodeError, ValueError) as exc:
            raise RuntimeError('ZOHO_STORAGE_STATE_JSON is invalid. Re-export the Zoho session with zoho_login.py and update the GitHub Actions secret.') from exc
        browser = pw.chromium.launch(headless=True)
        try:
            context = browser.new_context(
                storage_state=state_data, accept_downloads=True,
                viewport={'width': 1500, 'height': 950}
            )
        except Exception:
            browser.close()
            raise
        print('Using the protected Zoho session from GitHub Actions secrets.', flush=True)
        return browser, context

    if cloud_mode or mode == 'storage-state':
        raise RuntimeError('Cloud Zoho authentication is not configured. Add the ZOHO_STORAGE_STATE_JSON repository Actions secret or explicitly configure local-profile on a self-hosted Windows runner.')
    context = pw.chromium.launch_persistent_context(
        user_data_dir=str(CONFIG_DIR / 'chromium_profile'),
        headless=False, accept_downloads=True,
        viewport={'width': 1500, 'height': 950}
    )
    print('Using the signed-in local Windows Chromium profile.', flush=True)
    return None, context


def capture_latest(project, target_url, request_id):
    """Capture missing exports only; retain completed files across upload retries."""
    folder = request_download_folder(request_id)
    pdf_path = folder / 'survey_report.pdf'
    excel_path = folder / 'survey_responses.xlsx'
    pdf, excel = cached_exports(folder)

    if pdf and excel:
        print(
            f'Using both previously captured files for request {request_id}. '
            'Zoho will not be opened again.',
            flush=True
        )
        return pdf, excel

    saved = []
    target_url = valid_url(target_url) if target_url else 'https://survey.zoho.com/'

    with sync_playwright() as pw:
        browser, context = open_browser_context(pw)

        def record(download):
            suggested = Path(download.suggested_filename).name
            dest = folder / f'{len(saved) + 1:02d}_{suggested}'
            try:
                download.save_as(str(dest))
                saved.append(dest)
                print(f'Captured locally: {dest.name}', flush=True)
                logging.info('Captured download for request %s: %s', request_id, dest)
            except Exception:
                logging.exception('Could not save browser download for request %s', request_id)
                raise

        attached = set()

        def attach(page):
            if page not in attached:
                page.on('download', record)
                attached.add(page)

        try:
            context.on('page', attach)
            page = context.pages[0] if context.pages else context.new_page()
            for existing_page in context.pages:
                attach(existing_page)

            if not open_zoho_safely(page, target_url):
                raise RuntimeError(
                    'Zoho homepage refused navigation. Open the local browser and sign in.'
                )

            if target_url != 'https://survey.zoho.com/':
                page.goto(target_url, wait_until='domcontentloaded', timeout=60000)
                page.wait_for_timeout(2000)

            if zoho_route_error(page):
                raise RuntimeError(
                    'Zoho URL_RULE_NOT_CONFIGURED. Open the survey from the Zoho dashboard.'
                )

            if target_url == 'https://survey.zoho.com/':
                # Name-only mode: go to My Surveys and select the exact complete title.
                find_survey_by_name(page, project)
                if not survey_id(page.url):
                    raise RuntimeError('Survey dashboard URL has no numeric survey ID.')
                dashboard_title = page.get_by_text(project, exact=True)
                try:
                    exact_dashboard = any(
                        dashboard_title.nth(i).is_visible() and
                        normalize(dashboard_title.nth(i).inner_text()) == normalize(project)
                        for i in range(min(dashboard_title.count(), 8))
                    )
                except Exception:
                    exact_dashboard = False
                if not exact_dashboard:
                    raise RuntimeError('The opened survey dashboard title cannot be verified. Refusing export.')
                print('Survey identity verified by exact title.', flush=True)
            else:
                if not goto_survey(page, project):
                    raise RuntimeError('Survey not found at the provided URL.')
                verify_survey_identity(page, project, target_url)

            if not pdf or not is_valid_pdf(pdf_path):
                print('Starting summary PDF export...', flush=True)
                downloaded_pdf = export_with_retry(
                    page, saved, 'pdf', max_attempts=3, timeout_seconds=30
                )
                if not downloaded_pdf:
                    raise RuntimeError('Zoho did not return a new summary PDF.')
                pdf = persist_export(downloaded_pdf, pdf_path, is_valid_pdf)
                print(f'PDF safely cached: {pdf}', flush=True)
            else:
                print('PDF already cached; skipping PDF export.', flush=True)

            if not excel or not is_valid_excel(excel_path):
                print('Starting responses spreadsheet export...', flush=True)
                downloaded_excel = export_with_retry(
                    page, saved, 'xlsx', max_attempts=3, timeout_seconds=30
                )
                if not downloaded_excel:
                    raise RuntimeError('Zoho did not return a new responses spreadsheet.')
                excel = persist_export(downloaded_excel, excel_path, is_valid_excel)
                print(f'Excel safely cached: {excel}', flush=True)
            else:
                print('Excel already cached; skipping spreadsheet export.', flush=True)

            if not (is_valid_pdf(pdf_path) and is_valid_excel(excel_path)):
                raise RuntimeError('Both fresh Zoho exports were not captured and validated.')
            return pdf_path, excel_path
        finally:
            try:
                context.close()
            except Exception:
                logging.exception('Could not close Chromium context for request %s', request_id)
            if browser is not None:
                try:
                    browser.close()
                except Exception:
                    logging.exception('Could not close cloud Chromium browser for request %s', request_id)


def is_transient_github_error(exc):
    """Identify network/rate-limit/server errors worth retrying; never retry bad credentials."""
    if isinstance(exc, requests.exceptions.RequestException):
        return True
    message = str(exc).casefold()
    transient_markers = (
        'timed out', 'timeout', 'name resolution', 'failed to resolve',
        'connection reset', 'connection aborted', 'connection error',
        'temporarily unavailable', 'remote end closed', '429', '500',
        '502', '503', '504', 'rate limit'
    )
    return any(marker in message for marker in transient_markers)


def github_retry(operation, label, attempts=UPLOAD_ATTEMPTS):
    delays = (3, 6, 12, 20, 30)
    for attempt in range(1, attempts + 1):
        try:
            result = operation()
            if attempt > 1:
                print(f'{label}: succeeded on retry {attempt}/{attempts}.', flush=True)
            return result
        except Exception as exc:
            if not is_transient_github_error(exc) or attempt >= attempts:
                raise
            delay = delays[min(attempt - 1, len(delays) - 1)]
            print(
                f'{label}: temporary GitHub/network error on attempt '
                f'{attempt}/{attempts}: {str(exc)[:180]}',
                flush=True
            )
            print(f'Will retry in {delay} seconds. Local exports are preserved.', flush=True)
            logging.warning(
                '%s failed on attempt %s/%s: %s',
                label, attempt, attempts, exc
            )
            time.sleep(delay)


def update_status_safely(lib, item, status, message):
    return github_retry(
        lambda: update_request(lib, item, status, message),
        f'Updating request status to {status}',
        attempts=3
    )


def process(lib, item):
    request_id = item['id']
    project = item['project']
    print(f'\nProcessing request {request_id}: {project}', flush=True)

    try:
        item = update_status_safely(
            lib, item, 'processing', 'Opening Zoho or reusing locally cached exports'
        )
    except Exception:
        logging.exception('Could not mark request %s as processing', request_id)
        print(
            'Could not update the GitHub queue. No Zoho export was started. '
            'The request can be retried when GitHub connectivity returns.',
            flush=True
        )
        return False

    # Stage 1: capture/reuse the files. A Zoho/UI error is not an upload error.
    try:
        pdf, excel = capture_latest(project, item.get('url', ''), request_id)
        print('Both exports are safely stored locally:', flush=True)
        print('  PDF:  ', pdf, flush=True)
        print('  Excel:', excel, flush=True)
    except Exception as exc:
        logging.exception('Zoho capture failed for request %s', request_id)
        message = str(exc)
        status = (
            'login_required'
            if re.search(r'login|sign in|authentication|2fa|captcha', message, re.I)
            else 'error'
        )
        if status == 'login_required' and uses_local_profile():
            message = ('Zoho login required. Stop the runner, open Sign_In_Zoho_Once.bat, '
                       'sign in to Zoho Survey, press Enter to close its browser, '
                       'restart the runner and retry the same request. ' + message)
        try:
            update_status_safely(lib, item, status, message)
        except Exception:
            logging.exception('Could not update failed capture status for %s', request_id)
        print(f'Zoho capture failed: {message}', flush=True)
        return False

    # Stage 2: upload independently of Zoho, preserving cached files on failures.
    print('Uploading PDF, Excel and project manifest to private GitHub...', flush=True)
    try:
        github_retry(
            lambda: lib.save_project(project, pdf, excel),
            'Uploading project files to GitHub',
            attempts=UPLOAD_ATTEMPTS
        )
        print('GitHub project upload completed.', flush=True)
    except Exception as exc:
        logging.exception('GitHub upload failed for request %s', request_id)
        cloud_mode = os.environ.get('GITHUB_ACTIONS', '').lower() == 'true'
        if cloud_mode and uses_local_profile():
            message = ('PDF and Excel are cached on this Windows runner. GitHub upload failed. '
                       'Re-run the same request to reuse the cached exports. ' + str(exc))
            failure_status = 'error'
        elif cloud_mode:
            message = (
                'Zoho exports completed, but upload to the private GitHub library failed. '
                'GitHub-hosted runner files are temporary and will not persist after this job; '
                'retrying this request will repeat the exports. ' + str(exc)
            )
            failure_status = 'error'
        else:
            message = (
                'PDF and Excel are safely cached on this PC. GitHub upload has not completed; '
                'the helper will retry the upload without repeating Zoho exports. ' + str(exc)
            )
            failure_status = 'pending'
        try:
            update_status_safely(lib, item, failure_status, message)
            print(message, flush=True)
        except Exception:
            logging.exception(
                'Could not requeue upload for request %s; stale-processing recovery will retry it',
                request_id
            )
            print(
                'GitHub is unreachable and queue status could not be updated. '
                'Local exports remain cached; retry the same request after connectivity returns.',
                flush=True
            )
        return False

    # Stage 3: mark complete only after both files are uploaded.
    try:
        update_status_safely(
            lib, item, 'done',
            'Latest PDF and XLSX saved to the private Project Library'
        )
        print('\nSUCCESS. Project files are in the private GitHub library:', project, flush=True)
        return True
    except Exception:
        logging.exception('Files uploaded but could not mark request %s done', request_id)
        print(
            'Files were uploaded, but the completion status could not reach GitHub. '
            'Retry the same request to recover the status.',
            flush=True
        )
        return False


def processing_is_stale(item):
    if item.get('status') != 'processing':
        return False
    stamp = item.get('updated_at') or item.get('created_at')
    if not stamp:
        return True
    try:
        when = datetime.fromisoformat(stamp.replace('Z', '+00:00'))
        if when.tzinfo is None:
            when = when.replace(tzinfo=timezone.utc)
        return datetime.now(timezone.utc) - when > timedelta(minutes=STALE_PROCESSING_MINUTES)
    except (TypeError, ValueError):
        return True


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--once', action='store_true', help='Check queued requests once and exit')
    parser.add_argument(
        '--request-id', default='',
        help='Process exactly one pending request (used by GitHub Actions workflow_dispatch)'
    )
    parser.add_argument('--interval', type=int, default=20, help='Queue polling frequency in seconds')
    parser.add_argument(
        '--retry-request', default='',
        help='Explicitly requeue one failed request ID; cached exports are reused if available'
    )
    parser.add_argument(
        '--adopt-download-folder', default='',
        help='Copy the newest valid PDF/XLSX from an older local download folder before retrying'
    )
    args = parser.parse_args()

    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    DOWNLOADS_DIR.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        filename=str(LOG), level=logging.INFO,
        format='%(asctime)s %(levelname)s %(message)s'
    )

    cfg, token = get_credentials()
    lib = Library(cfg['repo'], token)
    cloud_mode = os.environ.get('GITHUB_ACTIONS', '').lower() == 'true'
    if cloud_mode and uses_local_profile():
        print('GitHub Actions self-hosted Windows worker active; using local Zoho profile.', flush=True)
    elif cloud_mode:
        print('GitHub Actions Zoho cloud worker active.', flush=True)
    else:
        print('Windows Zoho sync helper active. Leave Windows signed in.', flush=True)
    print('Export cache:', DOWNLOADS_DIR, flush=True)

    if args.request_id:
        item = get_request(lib, args.request_id.strip())
        if not item:
            parser.error('Request ID was not found in the GitHub queue.')
        if item.get('status') == 'done':
            print('This request is already complete; no duplicate export was started.', flush=True)
            return
        if item.get('status') == 'processing':
            if not processing_is_stale(item):
                parser.error('This request is already being processed. Wait for the active workflow to finish.')
            item = update_status_safely(
                lib, item, 'pending',
                'Recovered an interrupted cloud run; retrying the requested export'
            )
        elif item.get('status') in ('error', 'login_required'):
            item = update_status_safely(
                lib, item, 'pending',
                'Retrying the failed request in the cloud worker'
            )
        elif item.get('status') != 'pending':
            parser.error(f"Request status is {item.get('status')!r}; only pending or failed requests can run.")
        if not process(lib, item):
            raise SystemExit(1)
        return

    if args.retry_request:
        item = get_request(lib, args.retry_request.strip())
        if not item:
            parser.error('Request ID was not found in the GitHub queue.')
        if item.get('status') not in ('error', 'pending', 'processing', 'login_required'):
            parser.error(
                f"Request status is {item.get('status')!r}; only failed/pending requests can be retried."
            )
        if args.adopt_download_folder:
            adopt_legacy_downloads(item['id'], args.adopt_download_folder)
        item = update_status_safely(
            lib, item, 'pending', 'Manually retried; reuse any locally cached exports'
        )
        success = process(lib, item)
        if args.once:
            if not success:
                raise SystemExit(1)
            return

    while True:
        try:
            requests_list = list_requests(lib)
            work = []
            for item in reversed(requests_list):
                if item.get('status') == 'pending':
                    work.append(item)
                elif processing_is_stale(item):
                    logging.warning('Recovering stale processing request %s', item.get('id'))
                    try:
                        item = update_status_safely(
                            lib, item, 'pending',
                            'Recovered after an interrupted worker; reuse cached exports'
                        )
                        work.append(item)
                    except Exception:
                        logging.exception(
                            'Could not recover stale request %s', item.get('id')
                        )

            if not work:
                if args.once:
                    print('No pending requests found. Failed requests require --retry-request ID.', flush=True)
                else:
                    print('No pending Zoho sync requests.', flush=True)

            for item in work:
                process(lib, item)

        except Exception:
            logging.exception('Queue processing failed')
            print(
                'Queue check failed. See worker.log; the helper will retry on its next cycle.',
                flush=True
            )

        if args.once:
            break
        time.sleep(max(15, args.interval))


if __name__ == '__main__':
    main()
