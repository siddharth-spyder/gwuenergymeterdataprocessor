"""Upload and process jobs without importing the desktop application's UI."""
from contextlib import contextmanager
from pathlib import Path, PurePosixPath
import csv
import hashlib
import json
import os
import shutil
import signal
import stat
import subprocess
import sys
import tempfile
import time
from zipfile import ZipFile, BadZipFile

APP = Path(__file__).resolve().parent
SERVICE = Path(tempfile.gettempdir()) / 'winpm_cloud_pilot'
MAX_UPLOAD = 200 * 1024 * 1024
MAX_EXPANDED = 300 * 1024 * 1024
MAX_MEMBER = 40 * 1024 * 1024
MAX_REPORTS = 250
MAX_ENTRIES = 10000
JOB_TIMEOUT = 1800


class BusyError(RuntimeError):
    pass


@contextmanager
def exclusive_file(path):
    path.parent.mkdir(parents=True, exist_ok=True)
    handle = path.open('a+b')
    try:
        if os.name == 'nt':
            import msvcrt
            handle.seek(0, 2)
            if not handle.tell():
                handle.write(b'0')
                handle.flush()
            handle.seek(0)
            try:
                msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
            except OSError as error:
                raise BusyError('Another processing job is running. Please try again after it finishes.') from error
        else:
            import fcntl
            try:
                fcntl.flock(handle, fcntl.LOCK_EX | fcntl.LOCK_NB)
            except BlockingIOError as error:
                raise BusyError('Another processing job is running. Please try again after it finishes.') from error
        yield
    finally:
        handle.close()  # OS releases the lock, including after a process exits.


def new_workspace():
    SERVICE.mkdir(parents=True, exist_ok=True)
    sweep_expired()
    root = Path(tempfile.mkdtemp(prefix='session_', dir=SERVICE))
    root.chmod(0o700)
    touch(root)
    return root


def touch(root):
    (root / 'last_access').touch()


def sweep_expired():
    # Cleanup occurs on new visits; this is not an exact retention guarantee.
    cutoff = time.time() - 6 * 3600
    for root in list(SERVICE.glob('session_*'))[:100]:
        marker = root / 'last_access'
        try:
            if marker.stat().st_mtime >= cutoff:
                continue
            with exclusive_file(root / 'session.lock'):
                shutil.rmtree(root)
        except (BusyError, OSError):
            continue


def reset_workspace(root):
    with exclusive_file(root / 'session.lock'):
        shutil.rmtree(root)


def safe_member(name):
    name = name.replace('\\', '/')
    path = PurePosixPath(name)
    if path.is_absolute() or '..' in path.parts or any(':' in p for p in path.parts):
        raise ValueError(f'Unsafe path in ZIP: {name}')
    if not path.parts or len(name) > 700:
        raise ValueError('Invalid path in ZIP.')
    return path


def validate_xlsx(path):
    # Limit nested expansion before handing an uploaded workbook to openpyxl.
    try:
        with ZipFile(path) as book:
            entries = book.infolist()
            if len(entries) > MAX_ENTRIES or sum(i.file_size for i in entries) > 128 * 1024 * 1024:
                raise ValueError(f'Workbook is too large after decompression: {path.name}')
    except BadZipFile as error:
        raise ValueError(f'Invalid XLSX workbook: {path.name}') from error


def prepare_uploads(root, uploads):
    """Read archive file handles; preserve year/month folders, never execute uploads."""
    from inventory import identify_report, excluded_folder, inventory_reports
    if not uploads:
        raise ValueError('Choose a ZIP containing the raw Tabular Reports.')
    touch(root)
    candidate = Path(tempfile.mkdtemp(prefix='incoming_', dir=root))
    names = {}
    total_expanded = total_compressed = entries_seen = 0
    copied = ignored = 0
    try:
        for upload in uploads:
            upload.seek(0, 2)
            total_compressed += upload.tell()
            upload.seek(0)
            if total_compressed > MAX_UPLOAD:
                raise ValueError('Combined ZIP uploads exceed 200 MB. Upload one reporting year and boundary months.')
            try:
                archive = ZipFile(upload)
            except BadZipFile as error:
                raise ValueError('Upload a valid ZIP of raw reports, not the Windows application ZIP.') from error
            with archive:
                entries = archive.infolist()
                entries_seen += len(entries)
                if entries_seen > MAX_ENTRIES:
                    raise ValueError('Too many ZIP entries. Include only raw reports for the requested year.')
                for info in entries:
                    rel = safe_member(info.filename)
                    if info.is_dir():
                        continue
                    total_expanded += info.file_size
                    if total_expanded > MAX_EXPANDED:
                        raise ValueError('ZIP contents exceed the 300 MB decompressed limit.')
                    if stat.S_ISLNK(info.external_attr >> 16) or info.flag_bits & 1:
                        raise ValueError('Links and encrypted ZIP entries are not supported.')
                    if any(excluded_folder(p) or p.startswith('.') or p == '__MACOSX' for p in rel.parts[:-1]):
                        ignored += 1
                        continue
                    if rel.name.startswith('~$') or identify_report(rel.name) is None:
                        ignored += 1
                        continue
                    # Preserve PDF evidence so the pipeline detects PDF-only months.
                    if rel.suffix.lower() not in {'.xls', '.xlsx', '.pdf'}:
                        raise ValueError(f'Unsupported Tabular Report type: {rel.name}')
                    if info.file_size > MAX_MEMBER:
                        raise ValueError(f'Report exceeds the 40 MB limit: {rel.name}')
                    if copied >= MAX_REPORTS:
                        raise ValueError('Too many report files. Upload one year with its boundary months.')
                    destination = candidate.joinpath(*rel.parts)
                    canonical = str(rel).casefold()
                    if canonical in names:
                        raise ValueError(f'Duplicate path across uploaded ZIPs: {rel}. Upload each source once.')
                    names[canonical] = destination
                    destination.parent.mkdir(parents=True, exist_ok=True)
                    with archive.open(info) as source, destination.open('xb') as target:
                        shutil.copyfileobj(source, target, length=1024 * 1024)
                    if destination.suffix.lower() == '.xlsx':
                        validate_xlsx(destination)
                    copied += 1
        records = inventory_reports(root=candidate, include_unsupported=True)
        if not records:
            raise ValueError('No raw Tabular Reports found. Upload raw-data ZIPs, not the Windows app ZIP.')
        issues = [r for r in records if r['issues'] and r['extension'] != '.pdf']
        if issues:
            raise ValueError('\n'.join(f"{r['relative_path']}: {'; '.join(r['issues'])}" for r in issues[:12]))
        readable = [r for r in records if r['extension'] in {'.xls', '.xlsx'} and not r['issues']]
        years = sorted({r['year'] for r in readable if r['year'] is not None})
        if not years:
            raise ValueError('No identified Excel sources found. Keep report folders such as 2026-01 inside the ZIP.')
        raw = root / 'raw'
        if raw.exists():
            raise ValueError('A dataset is already loaded. Clear this session before uploading a different dataset.')
        candidate.rename(raw)
        # Re-inventory after the directory move; do not keep stale candidate paths.
        records = inventory_reports(root=raw, include_unsupported=True)
        return {'years': years, 'records': [
            {k: r[k] for k in ['relative_path', 'year', 'month', 'report_type', 'extension', 'issues']}
            for r in records
        ], 'reports': copied, 'ignored': ignored}
    finally:
        if candidate.exists():
            shutil.rmtree(candidate)


def processing_environment(root):
    root = Path(root).resolve()
    settings = root / 'settings.json'
    settings.write_text(json.dumps({'raw_root': str(root / 'raw'), 'output_root': str(root / 'results')}), encoding='utf-8')
    return {**os.environ, 'WINPM_SETTINGS_FILE': str(settings),
            'PYTHONIOENCODING': 'utf-8', 'MPLBACKEND': 'Agg',
            'OPENBLAS_NUM_THREADS': '1', 'OMP_NUM_THREADS': '1'}


def read_csv(path):
    with Path(path).open(newline='', encoding='utf-8-sig') as handle:
        return list(csv.DictReader(handle))


def run_year(root, year, progress=None, timeout=JOB_TIMEOUT):
    root = Path(root)
    touch(root)
    with exclusive_file(SERVICE / 'processing.lock'), exclusive_file(root / 'session.lock'):
        environment = processing_environment(root)
        log_path = root / f'processing_{year}.log'
        started = time.monotonic()
        process = None
        try:
            with log_path.open('w', encoding='utf-8') as log:
                process = subprocess.Popen(
                    [sys.executable, '-u', str(APP / 'pipeline.py'), '--year', str(int(year))],
                    cwd=APP, env=environment, stdout=log, stderr=subprocess.STDOUT,
                    start_new_session=os.name != 'nt',
                )
                while process.poll() is None:
                    elapsed = time.monotonic() - started
                    if elapsed > timeout:
                        raise TimeoutError('Processing exceeded 30 minutes. Download the log and try a smaller pilot dataset.')
                    if progress:
                        progress(int(elapsed), log_path)
                    touch(root)
                    time.sleep(.7)
                code = process.returncode
        finally:
            if process is not None and process.poll() is None:
                if os.name != 'nt':
                    os.killpg(process.pid, signal.SIGTERM)
                else:
                    process.terminate()
                try:
                    process.wait(timeout=10)
                except subprocess.TimeoutExpired:
                    if os.name != 'nt':
                        os.killpg(process.pid, signal.SIGKILL)
                    else:
                        process.kill()
                    process.wait()
        if code:
            raise RuntimeError('Processing failed. Expand or download the processing log below. A previous completed result, if any, remains separate.')
        current = root / 'results' / str(year) / 'current'
        if not (current / 'pipeline_status.json').is_file():
            raise RuntimeError('The process ended without a completed result.')
        return current


def result_zip(root, year):
    current = root / 'results' / str(year) / 'current'
    if not (current / 'pipeline_status.json').is_file():
        raise ValueError('No completed result available.')
    destination = root / f'WinPM_{year}_Results.zip'
    with ZipFile(destination, 'w', compression=8) as archive:
        for path in sorted(current.rglob('*')):
            if path.is_file():
                archive.write(path, path.relative_to(current).as_posix())
    return destination
