"""Read-only Box CCG access. Credentials remain server-side."""
from pathlib import Path
import hashlib
import json
import shutil
import tempfile
import time
import requests
from cloud_jobs import prepare_folder_uploads, safe_member, DISK_RESERVE
from inventory import excluded_folder, identify_report, identify_period


class BoxError(RuntimeError):
    pass


class BoxSource:
    def __init__(self, settings):
        self.settings = dict(settings)
        for key in ('client_id', 'client_secret', 'enterprise_id', 'folder_id'):
            if not str(self.settings.get(key, '')).strip():
                raise BoxError(f'Missing box.{key} in Streamlit Secrets.')
        for key in ('enterprise_id', 'folder_id'):
            if not str(self.settings[key]).isdigit():
                raise BoxError(f'box.{key} must be a numeric ID in quotes.')
        self.token = None
        self.expires = 0

    def authenticate(self):
        try:
            response = requests.post('https://api.box.com/oauth2/token', data={
                'grant_type': 'client_credentials',
                'client_id': self.settings['client_id'],
                'client_secret': self.settings['client_secret'],
                'box_subject_type': 'enterprise',
                'box_subject_id': self.settings['enterprise_id'],
            }, timeout=(15, 60))
        except requests.RequestException:
            raise BoxError('Cannot reach Box authentication. Try again.') from None
        with response:
            if response.status_code != 200:
                raise BoxError(f'Box authentication failed (HTTP {response.status_code}). Check credentials and administrator authorization.')
            result = response.json()
        self.token = result['access_token']
        self.expires = time.monotonic() + max(0, int(result.get('expires_in', 3600)) - 60)

    def get(self, endpoint, **kwargs):
        for attempt in range(4):
            if not self.token or time.monotonic() >= self.expires:
                self.authenticate()
            try:
                response = requests.get('https://api.box.com/2.0/' + endpoint,
                    headers={'Authorization': f'Bearer {self.token}'}, timeout=(15, 120), **kwargs)
            except requests.RequestException:
                raise BoxError('Box transfer failed. Try again; existing results are preserved.') from None
            if response.status_code == 401 and attempt < 3:
                response.close()
                self.token = None
                continue
            if response.status_code in (429, 500, 502, 503, 504) and attempt < 3:
                try:
                    delay = min(5, max(1, float(response.headers.get('Retry-After', 2))))
                except ValueError:
                    delay = 2
                response.close()
                time.sleep(delay)
                continue
            if response.status_code != 200:
                status = response.status_code
                response.close()
                raise BoxError(f'Box request failed (HTTP {status}). For 403/404, check service account folder access and download permission.')
            return response
        raise BoxError('Box is unavailable. Try again later.')

    def items(self, folder_id):
        marker = None
        seen = set()
        while True:
            params = {'usemarker': 'true', 'limit': 1000,
                      'fields': 'id,type,name,size,sha1,file_version,modified_at'}
            if marker:
                params['marker'] = marker
            with self.get(f'folders/{folder_id}/items', params=params) as response:
                page = response.json()
            yield from page.get('entries', [])
            marker = page.get('next_marker')
            if not marker:
                break
            if marker in seen:
                raise BoxError('Box pagination repeated. Folder listing was stopped rather than truncated.')
            seen.add(marker)

    def inventory(self, progress=None):
        """List metadata only; never download data while discovering years."""
        stack = [(str(self.settings['folder_id']), Path())]
        visited = set()
        records = []
        while stack:
            folder_id, parent = stack.pop()
            if folder_id in visited:
                raise BoxError('Repeated Box folder encountered. Check the source structure.')
            visited.add(folder_id)
            if progress:
                progress(f'Checking Box folders: {len(visited)}; report entries: {len(records)}')
            for item in self.items(folder_id):
                name = item['name']
                rel = safe_member((parent / name).as_posix())
                if len(safe_member(name).parts) != 1:
                    raise BoxError('Invalid file or folder name returned by Box.')
                if item['type'] == 'folder':
                    if not excluded_folder(name) and not name.startswith('.'):
                        stack.append((item['id'], Path(str(rel))))
                    continue
                if item['type'] != 'file' or name.startswith('~$') or identify_report(name) is None:
                    continue
                if rel.suffix.lower() not in {'.xls', '.xlsx', '.pdf'}:
                    continue
                year, month, issues = identify_period(Path(str(rel)))
                records.append({'relative_path': str(rel), 'year': year, 'month': month,
                    'report_type': identify_report(name), 'extension': rel.suffix.lower(),
                    'issues': issues, 'id': item['id'], 'size': item.get('size'),
                    'sha1': item.get('sha1'), 'version': (item.get('file_version') or {}).get('id'),
                    'modified_at': item.get('modified_at')})
        return records

    def download(self, record, destination):
        destination.parent.mkdir(parents=True, exist_ok=True)
        params = {'version': record['version']} if record.get('version') else {}
        digest = hashlib.sha1()
        count = 0
        try:
            with self.get(f"files/{record['id']}/content", params=params, stream=True) as response, destination.open('xb') as target:
                for chunk in response.iter_content(1024 * 1024):
                    if not chunk:
                        continue
                    if shutil.disk_usage(destination.parent).free - DISK_RESERVE < len(chunk):
                        raise BoxError('Insufficient server disk space. No new source dataset was installed.')
                    target.write(chunk)
                    digest.update(chunk)
                    count += len(chunk)
        except requests.RequestException:
            raise BoxError('Box download interrupted. Try again; existing results are preserved.') from None
        if record.get('size') is not None and count != record['size']:
            raise BoxError('Box file size changed or download was incomplete. Refresh the Box listing and retry.')
        if record.get('sha1') and digest.hexdigest().lower() != record['sha1'].lower():
            raise BoxError('Box download checksum did not match. Refresh the Box listing and retry.')


def select_records(records, year):
    return [r for r in records if r['year'] == year or
            r['month'] in {f'{year - 1}-12', f'{year + 1}-01'}]


class NamedUpload:
    def __init__(self, handle, name):
        self.handle, self.name = handle, name
    def seek(self, *args): return self.handle.seek(*args)
    def tell(self): return self.handle.tell()
    def read(self, *args): return self.handle.read(*args)


def prepare_box_year(source, root, records, year, progress=None):
    selected = sorted(select_records(records, year), key=lambda r: (r['relative_path'], r['id']))
    if not any(r['year'] == year and r['extension'] in {'.xls', '.xlsx'} for r in selected):
        raise BoxError('No Excel Tabular Reports exist for the selected year.')
    fingerprint = hashlib.sha256(json.dumps(selected, sort_keys=True).encode()).hexdigest()
    root = Path(root)
    root.mkdir(parents=True, exist_ok=True)
    marker = root / 'box_sources.json'
    if (root / 'raw').is_dir() and marker.exists() and json.loads(marker.read_text()).get('fingerprint') == fingerprint:
        return
    with tempfile.TemporaryDirectory(prefix='box_fetch_', dir=root) as temp:
        stage = Path(temp)
        handles = []
        try:
            uploads = []
            for index, record in enumerate(selected, 1):
                if progress:
                    progress(f'Downloading Box report {index}/{len(selected)}: {record["relative_path"]}')
                path = stage / 'downloads' / str(index)
                source.download(record, path)
                handle = path.open('rb')
                handles.append(handle)
                uploads.append(NamedUpload(handle, record['relative_path']))
            prepared = stage / 'prepared'
            prepared.mkdir()
            prepare_folder_uploads(prepared, uploads)
        finally:
            for handle in handles:
                handle.close()
        raw = root / 'raw'
        old = stage / 'previous_raw'
        if raw.exists():
            raw.rename(old)
        try:
            (prepared / 'raw').rename(raw)
        except Exception:
            if old.exists(): old.rename(raw)
            raise
        marker.write_text(json.dumps({'fingerprint': fingerprint}), encoding='utf-8')
