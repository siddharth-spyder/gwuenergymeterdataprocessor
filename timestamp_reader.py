from collections import Counter
from datetime import datetime, date, time
import math
import re

import xlrd
from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel

from inventory import inventory_reports
from excel_reader import inspect_workbook


FOOTER_PATTERN = re.compile(
    r"^ID:\s*"
    r"[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-"
    r"[0-9a-f]{4}-[0-9a-f]{12}\s*$",
    flags=re.IGNORECASE,
)

TEXT_TIMESTAMP_FORMATS = (
    "%m/%d/%Y %I:%M:%S %p",
    "%m/%d/%Y %I:%M %p",
    "%m/%d/%Y %H:%M:%S",
    "%m/%d/%Y %H:%M",
    "%Y-%m-%d %H:%M:%S",
    "%Y-%m-%d %H:%M:%S.%f",
    "%Y-%m-%dT%H:%M:%S",
    "%Y-%m-%dT%H:%M:%S.%f",
)


def is_blank(value):
    return value is None or (
        isinstance(value, str) and not value.strip()
    )


def parse_timestamp(value, *, datemode=None, epoch=None):
    """Parse a timestamp without guessing day/month order."""
    if isinstance(value, datetime):
        result = value

    elif isinstance(value, date):
        result = datetime.combine(value, time())

    elif isinstance(value, (int, float)) and not isinstance(value, bool):
        if not math.isfinite(value):
            raise ValueError("Nonfinite timestamp value")

        if datemode is not None:
            result = xlrd.xldate_as_datetime(value, datemode)
        elif epoch is not None:
            result = from_excel(value, epoch=epoch)
        else:
            raise ValueError("Excel date system is unavailable")

    elif isinstance(value, str):
        text = " ".join(value.replace("\xa0", " ").split())
        result = None

        for timestamp_format in TEXT_TIMESTAMP_FORMATS:
            try:
                result = datetime.strptime(text, timestamp_format)
                break
            except ValueError:
                continue

        if result is None:
            raise ValueError(f"Unrecognized timestamp: {value!r}")

    else:
        raise ValueError(f"Unsupported timestamp: {value!r}")

    if not isinstance(result, datetime):
        raise ValueError(f"Timestamp has no full date: {value!r}")

    if result.tzinfo is not None:
        raise ValueError("Timezone-aware timestamp requires review")

    if not 2000 <= result.year <= 2100:
        raise ValueError(f"Timestamp outside supported years: {result}")

    return result


def iter_timestamp_rows(record, sheet_info):
    """
    Yield timestamp records in source order.

    Repeated timestamps receive occurrence numbers within this sheet.
    Workbook resources close when iteration finishes.
    """
    header = sheet_info["header"]
    first_data_row = header["header_row"] + 1
    timestamp_index = header["timestamp_column"] - 1

    occurrences = Counter()
    path = record["path"]
    book = None

    try:
        if path.suffix.lower() == ".xls":
            book = xlrd.open_workbook(str(path), on_demand=True)
            sheet = book.sheet_by_name(sheet_info["sheet"])

            rows = (
                (index + 1, sheet.row_values(index))
                for index in range(first_data_row - 1, sheet.nrows)
            )

            timestamp_options = {"datemode": book.datemode}

        elif path.suffix.lower() == ".xlsx":
            book = load_workbook(
                path,
                read_only=True,
                data_only=True,
            )
            sheet = book[sheet_info["sheet"]]

            # Do not depend on missing/incorrect worksheet dimensions.
            sheet.reset_dimensions()

            max_column = max(
                [header["timestamp_column"]]
                + [
                    column["excel_column"]
                    for column in header["columns"]
                ]
            )

            rows = enumerate(
                sheet.iter_rows(
                    min_row=first_data_row,
                    max_col=max_column,
                    values_only=True,
                ),
                start=first_data_row,
            )

            timestamp_options = {"epoch": book.epoch}

        else:
            raise ValueError(f"Unsupported format: {path.suffix}")

        for excel_row, row in rows:
            # Stop before report IDs or subsequent helper content.
            if any(
                isinstance(value, str)
                and FOOTER_PATTERN.fullmatch(value.strip())
                for value in row
            ):
                break

            value = (
                row[timestamp_index]
                if timestamp_index < len(row)
                else None
            )

            if is_blank(value):
                # A completely blank row is harmless.
                # A blank timestamp beside measurements needs review.
                has_measurement = any(
                    column["excel_column"] <= len(row)
                    and not is_blank(row[column["excel_column"] - 1])
                    for column in header["columns"]
                )

                if has_measurement:
                    raise ValueError(
                        f"Excel row {excel_row}: measurements exist "
                        "but the timestamp is blank."
                    )

                continue

            try:
                timestamp = parse_timestamp(
                    value,
                    **timestamp_options,
                )
            except Exception as error:
                raise ValueError(
                    f"Excel row {excel_row}: {error}"
                ) from error

            occurrences[timestamp] += 1

            yield {
                "timestamp": timestamp,
                "timestamp_occurrence": occurrences[timestamp],
                "source_excel_row": excel_row,
            }

    finally:
        if book is not None:
            if path.suffix.lower() == ".xls":
                book.release_resources()
            else:
                book.close()


def inspect_year_timestamps(year):
    records = inventory_reports(year=year)

    if not records:
        raise ValueError(f"No source reports found for {year}.")

    summaries = []
    errors = []

    for record in records:
        try:
            if record["issues"]:
                raise ValueError("; ".join(record["issues"]))

            sheets = inspect_workbook(record)
            data_sheets = [
                item for item in sheets
                if item["header"] is not None
            ]

            if not data_sheets:
                raise ValueError("No Timestamp header found")

            for sheet_info in data_sheets:
                if sheet_info["header"]["issues"]:
                    raise ValueError(
                        "; ".join(sheet_info["header"]["issues"])
                    )

                timestamps = []
                steps = Counter()
                previous = None

                for item in iter_timestamp_rows(record, sheet_info):
                    current = item["timestamp"]
                    timestamps.append(current)

                    if previous is not None:
                        steps[current - previous] += 1

                    previous = current

                counts = Counter(timestamps)

                expected_minutes = (
                    15
                    if record["report_type"] == "IC / Cogen"
                    else 30
                )

                # Describe timing; do not classify gaps as parsing failures.
                positive_steps = {
                    step: count
                    for step, count in steps.items()
                    if step.total_seconds() > 0
                }

                common_step = (
                    max(positive_steps, key=positive_steps.get)
                    if positive_steps
                    else None
                )

                summaries.append({
                    "file": record["relative_path"],
                    "sheet": sheet_info["sheet"],
                    "report_type": record["report_type"],
                    "timestamp_rows": len(timestamps),
                    "first_timestamp": (
                        min(timestamps) if timestamps else None
                    ),
                    "last_timestamp": (
                        max(timestamps) if timestamps else None
                    ),
                    "usual_step": common_step,
                    "expected_minutes": expected_minutes,
                    "repeated_extra_rows": sum(
                        count - 1 for count in counts.values()
                    ),
                    "backward_steps": sum(
                        count
                        for step, count in steps.items()
                        if step.total_seconds() < 0
                    ),
                    "long_steps": sum(
                        count
                        for step, count in steps.items()
                        if step.total_seconds() > expected_minutes * 60
                    ),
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
        description="Inspect original WinPM timestamps."
    )
    parser.add_argument("--year", type=int, required=True)
    args = parser.parse_args()

    summaries, errors = inspect_year_timestamps(args.year)

    print(f"\nYear: {args.year}")
    print(f"Data sheets checked successfully: {len(summaries)}")
    print(f"Read/parse errors: {len(errors)}")

    for result in summaries:
        print(f"\n{result['file']} | {result['sheet']}")
        print(
            f"  Timestamp rows: {result['timestamp_rows']:,} | "
            f"First: {result['first_timestamp']} | "
            f"Last: {result['last_timestamp']}"
        )
        print(
            f"  Most common positive step: {result['usual_step']} | "
            f"Expected ordinary step: {result['expected_minutes']} minutes"
        )
        print(
            f"  Extra repeated-time rows: "
            f"{result['repeated_extra_rows']} | "
            f"Backward steps: {result['backward_steps']} | "
            f"Steps longer than ordinary interval: "
            f"{result['long_steps']}"
        )

    for error in errors:
        print(f"\nERROR: {error['file']}")
        print(f"  {error['error']}")

    print(
        "\nLong steps and repeated clock times are observations, "
        "not automatic corrections."
    )
    print("No timestamps filled, no readings deleted, no files changed.")

    if errors:
        raise SystemExit("Resolve timestamp parsing errors before continuing.")

    print("Timestamp parsing completed.")