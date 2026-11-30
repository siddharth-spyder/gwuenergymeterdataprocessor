from pathlib import Path
import calendar
from datetime import date
import csv
import json
import os
import subprocess
import sys

import streamlit as st

from config import load_paths, save_paths, validate_paths
RAW_ROOT, OUTPUT_ROOT = load_paths()
from inventory import inventory_reports
from upload_manager import save_uploaded_reports


APP_FOLDER = Path(__file__).resolve().parent

st.set_page_config(
    page_title="WinPM Processor",
    page_icon="⚡",
    layout="wide",
)

st.title("WinPM Data Processor")
st.caption("Yearly processing, coverage checks and Excel reports")


def read_rows(path):
    with path.open(newline="", encoding="utf-8-sig") as handle:
        return list(csv.DictReader(handle))


def show_results(year):
    current = Path(OUTPUT_ROOT) / str(year) / "current"
    backup = current.parent / "backup"

    if not current.is_dir():
        st.info("No completed managed results exist for this year.")
        return

    issues_path = current / f"winpm_{year}_review_issues.csv"
    if issues_path.is_file():
        issues = read_rows(issues_path)
        if issues:
            st.warning("Partial results: unresolved counter events remain. Affected Energy totals are blank; Demand and unaffected results are available.")
            st.dataframe(issues, use_container_width=True)
    st.subheader("Current results")
    st.code(str(current), language=None)

    status_path = current / "pipeline_status.json"

    if status_path.is_file():
        status = json.loads(
            status_path.read_text(encoding="utf-8")
        )
        st.caption(
            f"Last completed: {status.get('completed', 'Unknown')}"
        )

    coverage_path = current / f"winpm_{year}_coverage.csv"
    energy_path = current / f"winpm_{year}_energy_monthly.csv"

    if coverage_path.is_file():
        coverage = read_rows(coverage_path)

        missing = sum(
            int(row["missing_timestamp_rows"])
            for row in coverage
        )
        blank = sum(
            int(row["blank_demand"])
            for row in coverage
        )

        first, second, third = st.columns(3)
        first.metric("Monthly meter checks", len(coverage))
        second.metric("Missing meter/time records", f"{missing:,}")
        third.metric("Blank Demand measurements", f"{blank:,}")

        st.caption(
            "Missing records have no expected timestamp row. "
            "Blank measurements have a timestamp row but no Demand value."
        )

        with st.expander("Coverage details"):
            st.dataframe(coverage, use_container_width=True)

    if energy_path.is_file():
        energy = read_rows(energy_path)
        counts = {}

        for row in energy:
            label = row["reconciliation_status"]
            counts[label] = counts.get(label, 0) + 1

        with st.expander("Monthly Energy checks"):
            st.dataframe(
                [
                    {"Status": label, "Meter-month results": count}
                    for label, count in sorted(counts.items())
                ],
                use_container_width=True,
            )
            st.caption(
                "A daily/monthly match confirms arithmetic agreement. "
                "It does not independently validate source readings."
            )

    st.subheader("Excel reports")

    reports = sorted(
        path
        for path in (current / "reports").glob("*.xlsx")
        if ".checking." not in path.name
        and ".chart_check." not in path.name
        and not path.name.startswith("~$")
    )

    for path in reports:
        st.download_button(
            label=f"Download {path.name}",
            data=path.read_bytes(),
            file_name=path.name,
            mime=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            ),
            key=f"report_{year}_{path.name}",
        )

    if not reports:
        st.warning("No Excel reports found in the current results.")

    st.caption(
        "One previous successful result is retained."
        if backup.is_dir()
        else "No previous managed result exists yet."
    )


def choose_local_folder(initial):
    # A separate process keeps Tk on its own main thread.
    picker = (
        "import tkinter as tk; from tkinter import filedialog; import sys; "
        "root=tk.Tk(); root.withdraw(); root.attributes('-topmost', True); "
        "value=filedialog.askdirectory(parent=root, initialdir=sys.argv[1]); "
        "root.destroy(); print(value)"
    )
    result = subprocess.run(
        [sys.executable, "-c", picker, str(initial)],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
        env={**os.environ, "PYTHONIOENCODING": "utf-8"},
    )
    if result.returncode:
        raise RuntimeError("Folder picker could not open. Paste the folder path instead.")
    return result.stdout.strip()


st.sidebar.header("Folder settings")
st.sidebar.caption("Select the WinPM folder containing the year folders.")
for key, label, initial in [
    ("raw_folder_input", "Raw data folder", RAW_ROOT),
    ("output_folder_input", "Results folder", OUTPUT_ROOT),
]:
    st.session_state.setdefault(key, str(initial))
    if st.sidebar.button(f"Browse for {label.lower()}", key="browse_" + key):
        try:
            selected_folder = choose_local_folder(st.session_state[key])
            if selected_folder:
                st.session_state[key] = selected_folder
        except Exception as error:
            st.sidebar.error(str(error))
    st.sidebar.text_input(label, key=key)

if st.sidebar.button("Save folder settings", type="primary"):
    try:
        save_paths(st.session_state["raw_folder_input"], st.session_state["output_folder_input"])
        for key in ("upload_result", "processing_log", "uploaded_year"):
            st.session_state.pop(key, None)
        st.rerun()
    except Exception as error:
        st.sidebar.error(str(error))

try:
    validate_paths(RAW_ROOT, OUTPUT_ROOT)
except ValueError as error:
    st.info("Choose and save your raw data and results folders in the sidebar to begin.")
    st.caption(str(error))
    st.stop()

st.sidebar.caption("Active raw source folder")
st.sidebar.code(str(RAW_ROOT), language=None)


st.subheader("1. Upload monthly source reports")
st.caption(
    "Upload one IC/Cogen, one Ross and one SEH/Chiller Tabular Report "
    "for the selected month. Saving checks workbook headers; full data "
    "checks happen during processing."
)
with st.form("monthly_upload", clear_on_submit=False):
    left, right = st.columns(2)
    upload_year = left.number_input(
        "Upload year", min_value=2000, max_value=2100,
        value=date.today().year, step=1,
    )
    upload_month = right.selectbox(
        "Upload month", options=list(range(1, 13)),
        format_func=lambda number: calendar.month_name[number],
    )
    uploaded = st.file_uploader(
        "Three Tabular Reports", type=["xls", "xlsx"],
        accept_multiple_files=True,
    )
    replace_existing = st.checkbox(
        "Replace existing raw reports if their contents differ",
        value=False,
    )
    st.caption(
        "Identical files are skipped. Replacement overwrites the existing "
        "raw source after header checks. The output backup contains previous "
        "processed results, not a backup of replaced raw files."
    )
    save_clicked = st.form_submit_button("Validate headers and save reports")

if save_clicked:
    try:
        with st.spinner("Checking and saving source reports..."):
            upload_result = save_uploaded_reports(
                int(upload_year), int(upload_month),
                [(item.name, item.getvalue()) for item in uploaded],
                replace_existing=replace_existing,
            )
        st.session_state["upload_result"] = upload_result
        st.session_state["uploaded_year"] = int(upload_year)
        st.success("Source reports saved or unchanged files skipped. Process the year below.")
    except Exception as error:
        st.session_state.pop("upload_result", None)
        st.error(f"Upload was not completed: {error}")

if st.session_state.get("upload_result"):
    st.dataframe(st.session_state["upload_result"], use_container_width=True)

st.subheader("2. Process a reporting year")
records = inventory_reports()

years = sorted({
    row["year"]
    for row in records
    if row["year"] is not None
})

if not years:
    st.info("Upload the three reports above to add a reporting year.")
    st.stop()

year = st.sidebar.selectbox(
    "Reporting year",
    options=years,
    index=years.index(st.session_state.get("uploaded_year", years[-1]))
    if st.session_state.get("uploaded_year", years[-1]) in years else len(years) - 1,
)

selected = [row for row in records if row["year"] == year]

counts = {}
for row in selected:
    key = (row["month"], row["report_type"])
    counts[key] = counts.get(key, 0) + 1

with st.expander("Detected source reports", expanded=True):
    st.dataframe(
        [
            {
                "Month": month or "Unidentified",
                "Report group": report,
                "Files": count,
            }
            for (month, report), count in sorted(
                counts.items(),
                key=lambda item: (item[0][0] or "", item[0][1]),
            )
        ],
        use_container_width=True,
    )

    issues = [row for row in selected if row["issues"]]

    if issues:
        st.warning("Some source files require identification review.")
        for row in issues:
            st.write(row["relative_path"], row["issues"])

st.info(
    "Upload reports above or add them to the year/month folders, then process "
    "the year. Unchanged inputs reuse current results. Successful updates "
    "retain one backup; failed processing preserves existing results."
)

if st.button("Process selected year", type="primary"):
    pipeline = APP_FOLDER / "pipeline.py"

    if not pipeline.is_file():
        st.error(f"Pipeline file not found: {pipeline}")
    else:
        log = []
        progress_text = st.empty()

        environment = os.environ.copy()
        environment["PYTHONIOENCODING"] = "utf-8"

        with st.spinner("Processing. Keep the app running..."):
            try:
                process = subprocess.Popen(
                    [
                        sys.executable,
                        "-u",
                        str(pipeline),
                        "--year",
                        str(year),
                    ],
                    cwd=str(APP_FOLDER),
                    stdout=subprocess.PIPE,
                    stderr=subprocess.STDOUT,
                    text=True,
                    encoding="utf-8",
                    errors="replace",
                    env=environment,
                )

                for line in process.stdout:
                    log.append(line)
                    progress_text.code(
                        "".join(log[-12:]),
                        language=None,
                    )

                return_code = process.wait()

                st.session_state["processing_log"] = "".join(log)
                st.session_state["processing_year"] = year

                if return_code == 0:
                    st.success(
                        "Processing completed or unchanged results reused."
                    )
                else:
                    st.error(
                        "Processing failed. Review the log below. "
                        "Existing successful results were not intentionally "
                        "replaced by the failed build."
                    )

            except OSError as error:
                st.error(f"Could not start processing: {error}")

if st.session_state.get("processing_log"):
    with st.expander("Last processing log"):
        st.code(
            st.session_state["processing_log"],
            language=None,
        )

show_results(year)