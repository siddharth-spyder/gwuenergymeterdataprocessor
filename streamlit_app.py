from collections import Counter
from pathlib import Path
import json
import streamlit as st
from box_source import BoxSource, prepare_box_year
from cloud_jobs import (
    BusyError, new_workspace, touch, reset_workspace,
    prepare_folder_uploads, run_year, read_csv, result_zip,
)

st.set_page_config(page_title='WinPM Processor', page_icon='⚡', layout='wide')
st.title('WinPM Data Processor')
st.caption('Upload raw reports, check coverage and download Excel results.')
st.info('Hosted pilot: files are processed on the server. Download your results before leaving; server storage is temporary.')

if 'workspace' not in st.session_state or not Path(st.session_state['workspace']).is_dir():
    st.session_state['workspace'] = str(new_workspace())
    st.session_state.pop('dataset', None)
root = Path(st.session_state['workspace'])
touch(root)

with st.sidebar:
    st.header('This session')
    st.write('Your uploaded dataset and outputs are separate from other browser sessions.')
    if st.button('Clear uploaded data and results'):
        try:
            reset_workspace(root)
            for key in list(st.session_state):
                if key in {'workspace', 'dataset', 'cloud_year', 'last_error', 'prepared_download'} or str(key).startswith(('raw_upload_', 'box_')):
                    del st.session_state[key]
            st.rerun()
        except BusyError as error:
            st.warning(str(error))
    st.caption('One processing job runs at a time on this pilot server. Box uses the configured application service account.')

source_mode = st.radio('Source', ['Box folder', 'Upload local folder'], horizontal=True)
if source_mode == 'Box folder':
    st.subheader('1. Connect to the configured Box folder')
    st.caption('Lists folder metadata first. Report contents download directly from Box to the server only after you select a year.')
    try:
        box_source = BoxSource(st.secrets['box'])
    except Exception:
        st.error('Configure [box] client_id, client_secret, enterprise_id and folder_id in Streamlit Secrets. Do not put credentials in GitHub.')
        st.stop()
    if st.button('Connect / refresh Box years', type='primary'):
        status = st.empty()
        try:
            records = box_source.inventory(progress=status.info)
            years = sorted({r['year'] for r in records if r['year'] is not None and r['extension'] in {'.xls', '.xlsx'} and not r['issues']})
            if not years:
                raise ValueError('No dated Excel Tabular Reports found. Check the configured raw folder and its year/month structure.')
            st.session_state['box_records'] = records
            st.session_state['box_years'] = years
            st.session_state.pop('prepared_download', None)
        except Exception as error:
            st.error(str(error))
            st.stop()
        status.empty()
    if 'box_years' not in st.session_state:
        st.stop()
    year = st.selectbox('Reporting year', st.session_state['box_years'], index=len(st.session_state['box_years']) - 1, key='box_year')
    st.subheader('2. Process selected year')
    root = root / 'box_years' / str(year)
    root.mkdir(parents=True, exist_ok=True)
    records = st.session_state['box_records']
    selected = [r for r in records if r['year'] == year]
    st.dataframe([{k: r[k] for k in ('relative_path', 'month', 'report_type', 'issues')} for r in selected], width='stretch')
    st.caption('Processing refreshes Box metadata before fetching sources. Unchanged downloaded sources are reused within this session.')
else:
    st.subheader('1. Select your full raw data folder')
    with st.expander('How folder upload works', expanded='dataset' not in st.session_state):
        st.markdown("""
- Select the full **WinPM raw data folder**, containing all your year/month folders.
- Keep the existing structure, for example **WinPM/2025/2025-01/** and **WinPM/2026/2026-01/**.
- The browser uploads report files from the folder and its subfolders. No ZIP is needed.
- The app detects available years. You select which year to process next.
- Previous December and following January sources are used automatically when present.
- Excel Tabular Reports supply readings. Companion PDFs are retained for source checks.
- With Box Drive, make the source files available locally before selecting the folder.
    """)
        st.caption('The browser transfers files to this hosted server. Large folders depend on available server memory and storage; nothing is silently truncated.')
    
    if 'dataset' not in st.session_state:
        uploads = st.file_uploader('Select the full raw WinPM folder', type=None, accept_multiple_files='directory', key='raw_upload_files')
        if st.button('Check uploaded folder', disabled=not uploads, type='primary'):
            try:
                with st.spinner('Checking folder paths and detecting all available years...'):
                    st.session_state['dataset'] = prepare_folder_uploads(root, uploads)
                st.rerun()
            except Exception as error:
                st.error(str(error))
        st.stop()
    
    dataset = st.session_state['dataset']
    st.success(f"Loaded {dataset['reports']} Tabular Report files. Other selected files ignored: {dataset['ignored']}.")
    with st.expander('Detected source files'):
        st.dataframe(dataset['records'], width="stretch")
    
    st.subheader('2. Select a year and process')
    year = st.selectbox('Reporting year', options=dataset['years'], index=len(dataset['years']) - 1, key='cloud_year')
    selected = [r for r in dataset['records'] if r['year'] == year]
    counts = Counter((r['month'], r['report_type']) for r in selected if r['extension'] in {'.xls', '.xlsx'})
    st.dataframe([{'Month': m, 'Report group': g, 'Excel source versions': n} for (m, g), n in sorted(counts.items())], width="stretch")
    if any(n > 1 for n in counts.values()):
        st.warning('Some month/groups have multiple Excel sources. Equal values may combine; conflicting measurements stop processing.')
    previous = f'{year - 1}-12'
    if not any(r['month'] == previous and r['extension'] in {'.xls', '.xlsx'} for r in dataset['records']):
        st.warning('No previous-December Excel report exists in this uploaded folder. January Energy may lack its opening counter; missing values are not filled.')
    
log_path = root / f'processing_{year}.log'
if st.button('Process selected year', type='primary'):
    timer = st.empty()
    lines = st.empty()
    def progress(elapsed, path):
        timer.info(f'Processing {year}: {elapsed // 60} minutes {elapsed % 60} seconds. Keep this page open.')
        with path.open('rb') as handle:
            handle.seek(0, 2)
            handle.seek(max(0, handle.tell() - 3500))
            text = handle.read().decode('utf-8', errors='replace')
        lines.code('\n'.join(text.splitlines()[-10:]), language=None)
    try:
        if source_mode == 'Box folder':
            fresh_records = box_source.inventory(progress=timer.info)
            prepare_box_year(box_source, root, fresh_records, year, progress=timer.info)
        run_year(root, year, progress=progress)
        timer.success('Processing finished. Review coverage and any warnings below.')
        st.session_state.pop('last_error', None)
        st.session_state.pop('prepared_download', None)
    except BusyError as error:
        st.warning(str(error))
    except Exception as error:
        st.session_state['last_error'] = str(error)
        st.error(str(error))

if log_path.is_file():
    with st.expander('Processing log'):
        st.code(log_path.read_text(encoding='utf-8', errors='replace')[-40000:], language=None)
        st.download_button('Download processing log', data=log_path.read_bytes(), file_name=f'WinPM_{year}_processing.log')

current = root / 'results' / str(year) / 'current'
if not (current / 'pipeline_status.json').is_file():
    st.stop()
st.subheader('3. Review and download results')
issues_path = current / f'winpm_{year}_review_issues.csv'
issues = read_csv(issues_path) if issues_path.exists() else []
if issues:
    st.warning('PARTIAL ENERGY RESULTS: unresolved counter events remain. Affected daily/monthly meter Energy totals are blank. Review group subtotals before using them.')
    st.dataframe(issues, width="stretch")

coverage = read_csv(current / f'winpm_{year}_coverage.csv')
a, b, c = st.columns(3)
a.metric('Meter-month coverage checks', len(coverage))
b.metric('Missing meter/time records', f"{sum(int(r['missing_timestamp_rows']) for r in coverage):,}")
c.metric('Blank Demand measurements', f"{sum(int(r['blank_demand']) for r in coverage):,}")
st.caption('Zero missing timestamps does not mean all measurements are numeric. Energy reconciliation checks arithmetic, not independent source accuracy.')
with st.expander('Coverage and monthly Energy details'):
    st.dataframe(coverage, width="stretch")
    st.dataframe(read_csv(current / f'winpm_{year}_energy_monthly.csv'), width="stretch")
for report in sorted((current / 'reports').glob('*.xlsx')):
    st.download_button(f'Download {report.name}', data=report.read_bytes(), file_name=report.name,
                       mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', key=f'report_{year}_{report.name}')
if st.button('Prepare ZIP with Excel reports and audit CSVs'):
    with st.spinner('Preparing download...'):
        st.session_state['prepared_download'] = str(result_zip(root, year))
prepared = st.session_state.get('prepared_download')
if prepared and Path(prepared).name == f'WinPM_{year}_Results.zip' and Path(prepared).is_file():
    with Path(prepared).open('rb') as handle:
        st.download_button('Download all results', data=handle, file_name=f'WinPM_{year}_Results.zip', mime='application/zip')
st.caption('Download and save the files to your laptop or Box. This pilot does not provide persistent backups across server restarts or browser sessions.')
