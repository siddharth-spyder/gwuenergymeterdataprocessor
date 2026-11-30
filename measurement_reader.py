from collections import Counter, defaultdict
import math

import xlrd
from openpyxl import load_workbook

from inventory import inventory_reports
from excel_reader import inspect_workbook
from timestamp_reader import (
    FOOTER_PATTERN,
    is_blank,
    parse_timestamp,
)


def numeric_measurement(value):
    """Preserve blanks; accept finite numbers and numeric text."""
    if is_blank(value):
        return None

    if isinstance(value, bool):
        raise ValueError("Boolean measurement requires review")

    if isinstance(value, (int, float)):
        result = float(value)

    elif isinstance(value, str):
        # Do not silently interpret placeholders as zero or missing.
        try:
            result = float(value.strip())
        except ValueError as error:
            raise ValueError(
                f"Nonnumeric measurement: {value!r}"
            ) from error

    else:
        raise ValueError(
            f"Unsupported measurement: {value!r}"
        )

    if not math.isfinite(result):
        raise ValueError(f"Nonfinite measurement: {value!r}")

    return result


def iter_measurement_rows(record, sheet_info):
    """
    Yield one record per meter per source timestamp occurrence.

    Measurements remain in their original units:
      Demand: kW
      Energy counters: kWh
    """
    header = sheet_info["header"]

    if header is None:
        raise ValueError("Timestamp header is missing")

    if header["issues"]:
        raise ValueError("; ".join(header["issues"]))

    meter_columns = defaultdict(list)

    for column in header["columns"]:
        meter_columns[column["meter_tag"]].append(column)

    first_data_row = header["header_row"] + 1
    timestamp_index = header["timestamp_column"] - 1

    max_column = max(
        [header["timestamp_column"]]
        + [
            column["excel_column"]
            for column in header["columns"]
        ]
    )

    path = record["path"]
    book = None
    occurrences = Counter()

    try:
        if path.suffix.lower() == ".xls":
            book = xlrd.open_workbook(str(path), on_demand=True)
            sheet = book.sheet_by_name(sheet_info["sheet"])

            rows = (
                (
                    index + 1,
                    [
                        (
                            sheet.cell_value(index, column),
                            sheet.cell_type(index, column),
                        )
                        for column in range(
                            min(max_column, sheet.ncols)
                        )
                    ],
                )
                for index in range(first_data_row - 1, sheet.nrows)
            )

            timestamp_options = {"datemode": book.datemode}
            error_type = xlrd.XL_CELL_ERROR

        elif path.suffix.lower() == ".xlsx":
            book = load_workbook(
                path,
                read_only=True,
                data_only=True,
            )
            sheet = book[sheet_info["sheet"]]
            sheet.reset_dimensions()

            rows = (
                (
                    excel_row,
                    [
                        (cell.value, cell.data_type)
                        for cell in row
                    ],
                )
                for excel_row, row in enumerate(
                    sheet.iter_rows(
                        min_row=first_data_row,
                        max_col=max_column,
                    ),
                    start=first_data_row,
                )
            )

            timestamp_options = {"epoch": book.epoch}
            error_type = "e"

        else:
            raise ValueError(f"Unsupported format: {path.suffix}")

        for excel_row, cells in rows:
            values = [value for value, _ in cells]

            if any(
                isinstance(value, str)
                and FOOTER_PATTERN.fullmatch(value.strip())
                for value in values
            ):
                break

            timestamp_value = (
                values[timestamp_index]
                if timestamp_index < len(values)
                else None
            )

            if is_blank(timestamp_value):
                has_measurement = any(
                    column["excel_column"] <= len(values)
                    and not is_blank(
                        values[column["excel_column"] - 1]
                    )
                    for column in header["columns"]
                )

                if has_measurement:
                    raise ValueError(
                        f"Row {excel_row}: measurements exist "
                        "without a timestamp"
                    )

                continue

            if cells[timestamp_index][1] == error_type:
                raise ValueError(
                    f"Row {excel_row}: Excel error in timestamp"
                )

            try:
                timestamp = parse_timestamp(
                    timestamp_value,
                    **timestamp_options,
                )
            except Exception as error:
                raise ValueError(
                    f"Row {excel_row}: {error}"
                ) from error

            occurrences[timestamp] += 1
            occurrence = occurrences[timestamp]

            for meter, columns in sorted(meter_columns.items()):
                measurements = {}
                measurement_sources = {}

                for column in columns:
                    column_number = column["excel_column"]
                    index = column_number - 1

                    value, cell_type = (
                        cells[index]
                        if index < len(cells)
                        else (None, None)
                    )

                    if cell_type == error_type:
                        raise ValueError(
                            f"Row {excel_row}, column {column_number}: "
                            f"Excel error {value!r}"
                        )

                    try:
                        numeric = numeric_measurement(value)
                    except ValueError as error:
                        raise ValueError(
                            f"Row {excel_row}, column {column_number}, "
                            f"{meter}: {error}"
                        ) from error

                    field = column["measurement"]
                    measurements[field] = numeric

                    measurement_sources[field] = {
                        "source_file": record["relative_path"],
                        "source_sheet": sheet_info["sheet"],
                        "source_excel_row": excel_row,
                        "source_excel_column": column_number,
                    }

                yield {
                    "report_type": record["report_type"],
                    "report_month": record["month"],
                    "meter_tag": meter,
                    "timestamp": timestamp,
                    "timestamp_occurrence": occurrence,
                    "measurements": measurements,
                    "measurement_sources": measurement_sources,
                }

    finally:
        if book is not None:
            if path.suffix.lower() == ".xls":
                book.release_resources()
            else:
                book.close()


def inspect_year_measurements(year):
    records = inventory_reports(year=year)

    if not records:
        raise ValueError(f"No source reports found for {year}")

    summaries = []
    errors = []

    for record in records:
        try:
            if record["issues"]:
                raise ValueError("; ".join(record["issues"]))

            sheets = [
                item for item in inspect_workbook(record)
                if item["header"] is not None
            ]

            if not sheets:
                raise ValueError("No Timestamp header found")

            for sheet_info in sheets:
                by_meter = {}

                for item in iter_measurement_rows(record, sheet_info):
                    meter = item["meter_tag"]

                    if meter not in by_meter:
                        by_meter[meter] = {
                            "rows": 0,
                            "demand_numeric": 0,
                            "demand_blank": 0,
                            "demand_zero": 0,
                            "demand_negative": 0,
                            "numeric_fields": Counter(),
                        }

                    stats = by_meter[meter]
                    stats["rows"] += 1
                    demand = item["measurements"].get("demand_kw")

                    if demand is None:
                        stats["demand_blank"] += 1
                    else:
                        stats["demand_numeric"] += 1
                        stats["demand_zero"] += int(demand == 0)
                        stats["demand_negative"] += int(demand < 0)

                    for field, value in item["measurements"].items():
                        if value is not None:
                            stats["numeric_fields"][field] += 1

                for meter, stats in sorted(by_meter.items()):
                    summaries.append({
                        "file": record["relative_path"],
                        "sheet": sheet_info["sheet"],
                        "meter": meter,
                        **stats,
                    })

        except Exception as error:
            errors.append({
                "file": record["relative_path"],
                "error": f"{type(error).__name__}: {error}",
            })

    return summaries, errors


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="Check original WinPM numeric measurements."
    )
    parser.add_argument("--year", type=int, required=True)
    args = parser.parse_args()

    summaries, errors = inspect_year_measurements(args.year)

    print(f"\nYear: {args.year}")
    print(f"Source meter summaries: {len(summaries)}")
    print(f"Read/measurement errors: {len(errors)}")

    previous_source = None

    for result in summaries:
        source = (result["file"], result["sheet"])

        if source != previous_source:
            print(f"\n{source[0]} | {source[1]}")
            previous_source = source

        print(
            f"  {result['meter'].rsplit('.', 1)[-1]:10} | "
            f"Rows: {result['rows']:5,} | "
            f"Demand numeric: {result['demand_numeric']:5,} | "
            f"Blank: {result['demand_blank']:5,} | "
            f"Zero: {result['demand_zero']:5,} | "
            f"Negative: {result['demand_negative']:5,}"
        )

        print(
            "    Numeric Energy readings:",
            {
                field: count
                for field, count in result["numeric_fields"].items()
                if field.startswith("energy_")
            },
        )

    for error in errors:
        print(f"\nERROR: {error['file']}")
        print(f"  {error['error']}")

    print(
        "\nCounts describe each source separately. "
        "Overlapping sources have not been combined."
    )
    print(
        "Blanks remain missing; zeros and negative values are preserved."
    )
    print("No counter corrections, totals or output files created.")

    if errors:
        raise SystemExit(
            "Resolve measurement-reading errors before continuing."
        )

    print("Measurement reading completed.")