from collections import Counter
import re

import xlrd
from openpyxl import load_workbook

from config import REPORT_METERS
from inventory import inventory_reports


HEADER_SCAN_ROWS = 150

MEASUREMENTS = {
    "Block Demand Real Power (kW)": "demand_kw",
    "Real Energy Into the Load (kWh)": "energy_into_kwh",
    "Real Energy Out of the Load (kWh)": "energy_out_kwh",
    "Real Energy Total (kWh)": "energy_total_kwh",
    "Real Energy (kWh)": "energy_net_kwh",
    "Real Energy Into the Load Interval (kWh)": "energy_into_interval_kwh",
    "Real Energy Out of the Load Interval (kWh)": "energy_out_interval_kwh",
    "Real Power High (kW)": "demand_high_kw",
    "Real Power Low (kW)": "demand_low_kw",
    "Real Power Mean (kW)": "demand_mean_kw",
}

METER_PATTERN = re.compile(
    r"15KV_[A-Z0-9_]+\.(?:IC\d+|F\d+|COGEN|GEN_STEAM)\b",
    flags=re.IGNORECASE,
)


def normalize_text(value):
    if value is None:
        return ""

    return re.sub(
        r"\s+",
        " ",
        str(value).replace("\xa0", " "),
    ).strip()


NORMALIZED_MEASUREMENTS = {
    normalize_text(label).casefold(): field
    for label, field in MEASUREMENTS.items()
}


def inspect_header_rows(rows, report_type):
    """
    Return the first Timestamp header and its measurement columns.

    All reported row/column numbers are Excel's one-based numbers.
    """
    expected_meters = set(REPORT_METERS[report_type])

    for excel_row, row in enumerate(rows, start=1):
        timestamp_columns = [
            column
            for column, value in enumerate(row, start=1)
            if normalize_text(value).casefold() == "timestamp"
        ]

        if not timestamp_columns:
            continue

        if len(timestamp_columns) != 1:
            raise ValueError(
                f"Row {excel_row}: multiple Timestamp columns."
            )

        columns = []
        issues = []
        seen = set()

        for excel_column, value in enumerate(row, start=1):
            text = normalize_text(value)

            if not text:
                continue

            match = METER_PATTERN.search(text)

            if match is None:
                continue

            meter = match.group(0).upper()
            measurement_text = text[match.end():].strip()

            field = NORMALIZED_MEASUREMENTS.get(
                measurement_text.casefold()
            )

            if meter not in expected_meters:
                issues.append(
                    f"Unexpected meter in column {excel_column}: {meter}"
                )

            if field is None:
                issues.append(
                    f"Unknown measurement in column {excel_column}: "
                    f"{measurement_text!r}"
                )
                continue

            key = (meter, field)

            if key in seen:
                issues.append(
                    f"Duplicate measurement column: {meter} / {field}"
                )

            seen.add(key)

            columns.append({
                "excel_column": excel_column,
                "meter_tag": meter,
                "measurement": field,
                "source_header": str(value),
            })

        found_meters = {column["meter_tag"] for column in columns}

        for meter in sorted(expected_meters - found_meters):
            issues.append(f"Expected meter not found: {meter}")

        for meter in sorted(expected_meters):
            if (meter, "demand_kw") not in seen:
                issues.append(f"Demand column not found: {meter}")

        return {
            "header_row": excel_row,
            "timestamp_column": timestamp_columns[0],
            "columns": columns,
            "issues": issues,
        }

    return None


def inspect_workbook(record):
    """Inspect every sheet while ensuring the workbook is closed."""
    path = record["path"]
    IONS = record["report_type"]

    if IONS not in REPORT_METERS:
        raise ValueError(f"Unknown report group: {IONS}")

    results = []

    if path.suffix.lower() == ".xls":
        book = xlrd.open_workbook(str(path), on_demand=True)

        try:
            for sheet_name in book.sheet_names():
                sheet = book.sheet_by_name(sheet_name)

                rows = (
                    sheet.row_values(index)
                    for index in range(
                        min(HEADER_SCAN_ROWS, sheet.nrows)
                    )
                )

                header = inspect_header_rows(rows, IONS)

                results.append({
                    "file": record["relative_path"],
                    "month": record["month"],
                    "report_type": IONS,
                    "sheet": sheet_name,
                    "worksheet_rows": sheet.nrows,
                    "worksheet_columns": sheet.ncols,
                    "header": header,
                })

        finally:
            book.release_resources()

    elif path.suffix.lower() == ".xlsx":
        book = load_workbook(
            path,
            read_only=True,
            data_only=True,
        )

        try:
            for sheet in book.worksheets:
                rows = sheet.iter_rows(
                    min_row=1,
                    max_row=HEADER_SCAN_ROWS,
                    values_only=True,
                )

                header = inspect_header_rows(rows, IONS)

                results.append({
                    "file": record["relative_path"],
                    "month": record["month"],
                    "report_type": IONS,
                    "sheet": sheet.title,
                    "worksheet_rows": sheet.max_row,
                    "worksheet_columns": sheet.max_column,
                    "header": header,
                })

        finally:
            book.close()

    else:
        raise ValueError(f"Unsupported workbook format: {path.suffix}")

    return results


def check_year_headers(year):
    records = inventory_reports(year=year)

    if not records:
        raise ValueError(f"No source reports found for {year}.")

    results = []
    errors = []

    for record in records:
        if record["issues"]:
            errors.append({
                "file": record["relative_path"],
                "error": "; ".join(record["issues"]),
            })
            continue

        try:
            sheets = inspect_workbook(record)
            results.extend(sheets)

            if not any(item["header"] is not None for item in sheets):
                errors.append({
                    "file": record["relative_path"],
                    "error": "No Timestamp header found in any sheet.",
                })

        except Exception as error:
            errors.append({
                "file": record["relative_path"],
                "error": f"{type(error).__name__}: {error}",
            })

    return results, errors


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="Check WinPM worksheet headers and meter columns."
    )
    parser.add_argument("--year", type=int, required=True)
    args = parser.parse_args()

    results, errors = check_year_headers(args.year)

    found = [item for item in results if item["header"] is not None]

    print(f"\nYear: {args.year}")
    print(f"Worksheets inspected: {len(results)}")
    print(f"Worksheets with Timestamp headers: {len(found)}")
    print(f"Workbook errors: {len(errors)}")

    print("\nHEADER CHECKS")

    issue_count = 0

    for item in found:
        header = item["header"]
        counts = Counter(
            column["measurement"]
            for column in header["columns"]
        )

        print(f"\n{item['file']} | Sheet: {item['sheet']}")
        print(
            f"  Header row: {header['header_row']} | "
            f"Timestamp column: {header['timestamp_column']} | "
            f"Measurement columns: {len(header['columns'])}"
        )
        print(f"  Measurement types: {dict(counts)}")

        for issue in header["issues"]:
            issue_count += 1
            print(f"  REVIEW: {issue}")

    for error in errors:
        print(f"\nERROR: {error['file']}")
        print(f"  {error['error']}")

    print(f"\nHeader issues: {issue_count}")
    print("No measurements calculated and no files changed.")

    if errors or issue_count:
        raise SystemExit(
            "Header checks require review before reading measurements."
        )

    print("Header checks passed.")