from pathlib import Path
from datetime import datetime
from importlib.metadata import version
from zipfile import ZipFile
import csv
import argparse
import json
import sys

from config import RAW_ROOT, OUTPUT_ROOT, SUPPORTED_EXTENSIONS, check_config
from inventory import inventory_reports
from run_manager import make_fingerprint, managed_run
from export_results import export_year
from cogen_report import build_cogen_report
from ross_seh_report import build_ross_report


APP_FOLDER = Path(__file__).resolve().parent

CODE_FILES = [
    "config.py",
    "inventory.py",
    "excel_reader.py",
    "timestamp_reader.py",
    "measurement_reader.py",
    "year_preparation.py",
    "coverage.py",
    "counter_review.py",
    "counter_decisions.py",
    "energy_calculations.py",
    "demand_calculations.py",
    "export_results.py",
    "cogen_report.py",
    "ross_seh_report.py",
    "chart_formatting.py",
    "run_manager.py",
    "pipeline.py",
]


def check_unsupported_sources(year):
    """Ignore companion PDFs only where a readable source also exists."""
    relevant = [
        row for row in inventory_reports(include_unsupported=True)
        if row["year"] == year or row["month"] in {
            f"{year - 1}-12", f"{year + 1}-01",
        }
    ]
    readable = {
        (row["month"], row["report_type"])
        for row in relevant
        if row["extension"] in SUPPORTED_EXTENSIONS and not row["issues"]
    }
    notices = []
    unresolved = []
    for row in relevant:
        if row["extension"] in SUPPORTED_EXTENSIONS:
            continue
        key = (row["month"], row["report_type"])
        if row["month"] is None or row["report_type"] == "UNRECOGNIZED":
            unresolved.append(row["relative_path"])
        elif key not in readable:
            unresolved.append(
                f"{row['relative_path']} - no readable Excel report for "
                f"{row['month']} / {row['report_type']}"
            )
        else:
            notices.append(row["relative_path"])
    if unresolved:
        raise ValueError(
            "Unsupported sources have no identified Excel counterpart. "
            "Processing stopped to avoid silently omitting source data. "
            "Add the corresponding .xls or .xlsx reports; renaming a PDF "
            "does not convert it.\n" + "\n".join(unresolved)
        )
    for name in notices:
        print(f"Ignored unsupported companion (Excel source exists): {name}")
    return notices


def input_fingerprint(year, cogen_template, ross_template):
    records = [
        record
        for record in inventory_reports()
        if record["year"] == year
        or record["month"] in {
            f"{year - 1}-12",
            f"{year + 1}-01",
        }
    ]

    if not any(record["year"] == year for record in records):
        raise ValueError(f"No source reports found for {year}.")

    files = []

    for record in records:
        if record["issues"]:
            raise ValueError(
                f"{record['relative_path']}: "
                + "; ".join(record["issues"])
            )

        files.append((
            "source/" + record["relative_path"].replace("\\", "/"),
            record["path"],
        ))

    for name in CODE_FILES:
        path = APP_FOLDER / name

        if not path.is_file():
            raise FileNotFoundError(path)

        files.append(("code/" + name, path))

    files.extend([
        ("template/cogen", cogen_template),
        ("template/ross", ross_template),
    ])

    settings = {
        "year": year,
        "raw_root": str(Path(RAW_ROOT).resolve()),
        "python": sys.version,
        "packages": {
            name: version(name)
            for name in [
                "openpyxl",
                "xlrd",
                "pandas",
                "numpy",
                "matplotlib",
            ]
        },
    }

    return make_fingerprint(files, settings)


def add_review_notices(folder, year, report_paths):
    """Put outstanding source issues inside both delivered workbooks."""
    from openpyxl import load_workbook
    issue_path = folder / f"winpm_{year}_review_issues.csv"
    with issue_path.open(newline="", encoding="utf-8-sig") as handle:
        issues = list(csv.DictReader(handle))
    if not issues:
        return
    for report_path in report_paths:
        book = load_workbook(report_path)
        try:
            # Check withheld meter-month values survived report generation.
            # Never allow a blank Energy result to become zero in Excel.
            with (folder / f"winpm_{year}_energy_monthly.csv").open(
                newline="", encoding="utf-8-sig"
            ) as handle:
                affected = [r for r in csv.DictReader(handle)
                            if r["energy_status"] == "COUNTER_EVENT_REQUIRES_REVIEW"]
            def normalized(value):
                text = str(value or "").strip().upper().rsplit(".", 1)[-1]
                return "F" + str(int(text[1:])) if text.startswith("F") and text[1:].isdigit() else text
            energy_sheet = book["kWh-Monthly"] if "kWh-Monthly" in book.sheetnames else None
            ross_book = "ross" in Path(report_path).name.lower()
            for result in affected:
                belongs = (result["report_type"] != "IC / Cogen") if ross_book else (result["report_type"] == "IC / Cogen")
                if not belongs:
                    continue
                label = normalized(result["meter_tag"])
                alias = {"COGEN": "CTG", "GEN_STEAM": "STG"}.get(label, label)
                if energy_sheet is None:
                    raise ValueError("Partial results require a kWh-Monthly sheet with blank affected meter values.")
                columns = [cell.column for cell in energy_sheet[5]
                           if normalized(cell.value) in {label, alias}]
                month = int(result["month"][-2:])
                if len(columns) != 1:
                    raise ValueError(f"Cannot verify withheld Energy header for {label} in {report_path}.")
                cell = energy_sheet.cell(5 + month, columns[0])
                if cell.value not in (None, ""):
                    raise ValueError(f"Withheld Energy must be blank: {report_path}, {cell.coordinate}. Update the report generator; no results promoted.")
            if "Review Required" in book.sheetnames:
                del book["Review Required"]
            sheet = book.create_sheet("Review Required", 0)
            sheet.append(["PARTIAL RESULTS - COUNTER REVIEW REQUIRED"])
            sheet.append(["Affected daily and monthly meter Energy values are withheld. Demand values are unchanged."])
            sheet.append(["Group Energy values can be partial; consult the Energy CSV and review notes before using totals."])
            sheet.append(["No rollover correction or Demand-based replacement was applied to unresolved events."])
            fields = ["meter", "field", "start", "end", "raw_change_kwh", "decision_note"]
            sheet.append(fields)
            for issue in issues:
                sheet.append([issue.get(field, "") for field in fields])
            sheet.freeze_panes = "A6"
            sheet.sheet_properties.tabColor = "FF9900"
            for column in "ABCDEF":
                sheet.column_dimensions[column].width = 30 if column != "F" else 80
            from openpyxl.styles import Alignment, Font
            for row in sheet:
                for cell in row:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
            sheet["A1"].font = Font(bold=True, color="C00000", size=14)
            sheet.row_dimensions[1].height = 32
            sheet.row_dimensions[2].height = 44
            sheet.row_dimensions[3].height = 44
            book.active = 0
            book.save(report_path)
        finally:
            book.close()


def verify_final_outputs(folder, year, cogen_path, ross_path):
    status_path = folder / "run_status.json"
    status = json.loads(status_path.read_text(encoding="utf-8"))

    if status["status"] != "CSV_EXPORT_VERIFIED":
        raise ValueError("CSV export did not pass verification.")

    required = ["run_status.json"]

    for item in status["files"]:
        if item.get("verified") is not True:
            raise ValueError(
                f"Unverified CSV: {item.get('file')}"
            )

        path = folder / item["file"]

        if not path.is_file():
            raise FileNotFoundError(path)

        required.append(item["file"])

    for report in [Path(cogen_path), Path(ross_path)]:
        if not report.is_file():
            raise FileNotFoundError(report)

        with ZipFile(report) as archive:
            bad_file = archive.testzip()

            if bad_file:
                raise ValueError(
                    f"Workbook archive failed: {report.name}: {bad_file}"
                )

        required.append(report.relative_to(folder).as_posix())

    # Normal processing must not produce repair backups or
    # leftover temporary workbooks.
    for path in folder.rglob("*"):
        if path.is_dir() and "backup" in path.name.lower():
            raise ValueError(
                f"Unexpected backup folder in staging: {path}"
            )

        if path.is_file() and any(
            marker in path.name
            for marker in [
                ".checking.",
                ".chart_check.",
                ".enhancing.",
                ".before_heading_fix.",
            ]
        ):
            raise ValueError(
                f"Unexpected temporary or backup file: {path}"
            )

    return required


def process_year(year, cogen_template=None, ross_template=None):
    cogen_template = (
        cogen_template
        or APP_FOLDER / "templates" / "cogen_template.xlsx"
    )
    ross_template = (
        ross_template
        or APP_FOLDER / "templates" / "ross_seh_template.xlsx"
    )
    check_config()

    cogen_template = Path(cogen_template).resolve()
    ross_template = Path(ross_template).resolve()

    for path in [cogen_template, ross_template]:
        if not path.is_file():
            raise FileNotFoundError(path)

    print("\nChecking source, code and template fingerprints...")

    unsupported_companions = check_unsupported_sources(year)

    fingerprint = input_fingerprint(
        year,
        cogen_template,
        ross_template,
    )

    with managed_run(
        OUTPUT_ROOT,
        year,
        fingerprint,
    ) as workspace:

        if workspace.reused:
            print("\nInputs and processing settings are unchanged.")
            print("Existing verified results reused.")
            print("No processing or new backup was needed.")
            print(f"\nCurrent results:\n{workspace.folder}")
            return workspace.folder

        print("\nBuilding new results in staging...")

        folder = export_year(
            year,
            run_folder=workspace.folder,
        )

        print("\nCreating Cogen/PEPCO workbook...")
        cogen_path = build_cogen_report(
            folder,
            cogen_template,
        )

        print("\nCreating Ross/SEH workbook...")
        ross_path = build_ross_report(
            folder,
            ross_template,
        )

        add_review_notices(folder, year, [cogen_path, ross_path])
        print("\nChecking completed output files...")
        required = verify_final_outputs(
            folder,
            year,
            cogen_path,
            ross_path,
        )

        summary_path = folder / "pipeline_status.json"
        summary_path.write_text(
            json.dumps(
                {
                    "year": year,
                    "status": "COMPLETED",
                    "result_quality": json.loads((folder / "run_status.json").read_text(encoding="utf-8")).get("result_quality", "UNKNOWN"),
                    "completed": datetime.now().isoformat(),
                    "cogen_report": Path(cogen_path).name,
                    "ross_report": Path(ross_path).name,
                    "excluded_unsupported_companions": unsupported_companions,
                    "notes": [
                        "CSV and report-generation checks completed.",
                        "Source coverage limitations remain applicable.",
                        "Excel chart appearance requires visual review.",
                    ],
                },
                indent=2,
            ),
            encoding="utf-8",
        )
        required.append("pipeline_status.json")

        current = workspace.commit(required)

        print(f"\nCurrent results:\n{current}")

        backup = current.parent / "backup"

        if backup.exists():
            print(f"\nOne previous successful result:\n{backup}")
        else:
            print("\nFirst managed run: no previous backup exists.")

        print("\nRaw source files were not changed.")
        return current


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Process and manage one WinPM reporting year."
    )
    parser.add_argument("--year", type=int, required=True)
    parser.add_argument("--cogen-template", default=None)
    parser.add_argument("--ross-template", default=None)
    args = parser.parse_args()

    process_year(
        args.year,
        args.cogen_template,
        args.ross_template,
    )