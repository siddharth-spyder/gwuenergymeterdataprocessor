from pathlib import Path
from collections import Counter, defaultdict
import re

from config import (
    RAW_ROOT,
    OUTPUT_ROOT,
    SUPPORTED_EXTENSIONS,
    check_config,
    load_paths,
)


MONTH_PATTERN = re.compile(
    r"(?<!\d)(20\d{2})[-_](0[1-9]|1[0-2])(?!\d)"
)

YEAR_PATTERN = re.compile(r"20\d{2}")


def identify_report(filename):
    """Identify the report group from the source filename."""
    name = filename.lower()

    if "tabular" not in name:
        return None

    if "ross" in name:
        return "Ross Hall"

    if "seh" in name and "chiller" in name:
        return "SEH & Chiller"

    if (
        "ic1" in name
        and any(token in name for token in ("ct", "stg", "cogen"))
    ):
        return "IC / Cogen"

    return "UNRECOGNIZED"


def excluded_folder(name):
    """Exclude generated outputs, not old/revised source versions."""
    name = name.lower()

    return (
        name.startswith("processed")
        or name.startswith("backup")
        or name in {
            ".venv",
            "__pycache__",
            ".git",
            "ross_seh_reports",
            "cogen_pepco_stacked_demand_plots",
            "ross_seh_stacked_demand_plots",
        }
    )


def identify_period(relative_path):
    """
    Read the month from the nearest containing month folder.

    Use the filename only when no month folder is present.
    Report conflicts rather than silently choosing between them.
    """
    folder_months = []

    for part in relative_path.parts[:-1]:
        matches = MONTH_PATTERN.findall(part)
        folder_months.extend(
            f"{year}-{month}" for year, month in matches
        )

    filename_months = {
        f"{year}-{month}"
        for year, month in MONTH_PATTERN.findall(relative_path.stem)
    }

    issues = []

    if len(set(folder_months)) > 1:
        issues.append(
            "Conflicting month folders: "
            + ", ".join(sorted(set(folder_months)))
        )

    if len(filename_months) > 1:
        issues.append("Multiple report months in filename")

    month = (
        folder_months[-1]
        if folder_months
        else next(iter(filename_months))
        if len(filename_months) == 1
        else None
    )

    if month and filename_months and filename_months != {month}:
        issues.append(
            f"Folder month {month} differs from filename month "
            + ", ".join(sorted(filename_months))
        )

    folder_years = {
        int(part)
        for part in relative_path.parts[:-1]
        if YEAR_PATTERN.fullmatch(part)
    }

    if len(folder_years) > 1:
        issues.append("Conflicting year folders")

    year = (
        int(month[:4])
        if month
        else next(iter(folder_years))
        if len(folder_years) == 1
        else None
    )

    if year is not None and folder_years and folder_years != {year}:
        issues.append("Report month differs from containing year folder")

    if year is None:
        issues.append("Year could not be identified")

    if month is None:
        issues.append("Month could not be identified")

    return year, month, issues


def inventory_reports(root=None, year=None, include_unsupported=False):
    """
    Return source-file records.

    Old and revised versions remain separate records.
    Unsupported formats are excluded unless include_unsupported=True.
    Nothing is merged or deleted.
    """
    configured_raw, configured_output = load_paths()
    root = Path(configured_raw if root is None else root).resolve()

    if not root.is_dir():
        raise FileNotFoundError(root)

    records = []
    output_root = configured_output.resolve()

    for path in sorted(root.rglob("*")):
        if not path.is_file():
            continue

        if path.name.startswith("~$"):
            continue

        relative = path.relative_to(root)

        if any(excluded_folder(part) for part in relative.parts[:-1]):
            continue

        if output_root == path.resolve() or output_root in path.resolve().parents:
            continue

        report = identify_report(path.name)

        if report is None:
            continue

        source_year, month, issues = identify_period(relative)

        if year is not None and source_year != year:
            continue

        if path.suffix.lower() not in SUPPORTED_EXTENSIONS:
            if not include_unsupported:
                continue
            issues.append(
                f"Unsupported file extension: {path.suffix}"
            )

        if report == "UNRECOGNIZED":
            issues.append("Report group could not be identified")

        records.append({
            "path": path,
            "relative_path": str(relative),
            "year": source_year,
            "month": month,
            "report_type": report,
            "extension": path.suffix.lower(),
            "size_bytes": path.stat().st_size,
            "issues": issues,
        })

    return records


def print_inventory(records):
    print(f"\nTabular report files found: {len(records)}")

    counts = Counter(
        (record["year"], record["report_type"])
        for record in records
    )

    years = sorted({
        record["year"]
        for record in records
        if record["year"] is not None
    })

    print("\nYear | IC/Cogen | Ross | SEH/Chiller")

    for year in years:
        print(
            f"{year} | "
            f"{counts[(year, 'IC / Cogen')]:8} | "
            f"{counts[(year, 'Ross Hall')]:4} | "
            f"{counts[(year, 'SEH & Chiller')]:11}"
        )

    grouped = defaultdict(list)

    for record in records:
        if record["month"] is not None:
            grouped[
                (record["month"], record["report_type"])
            ].append(record)

    duplicates = {
        key: members
        for key, members in grouped.items()
        if len(members) > 1
    }

    print(
        "\nMonth/report groups with multiple source versions:",
        len(duplicates),
    )

    for (month, report), members in sorted(duplicates.items()):
        print(f"\n{month} | {report}")

        for record in members:
            print("  ", record["relative_path"])

    flagged = [record for record in records if record["issues"]]

    print("\nFiles needing identification review:", len(flagged))

    for record in flagged:
        print("\n", record["relative_path"])

        for issue in record["issues"]:
            print("  -", issue)

    print(
        "\nInventory only. Duplicate versions were not added together."
    )
    print("No source files or output files were changed.")


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="Inspect available WinPM source reports."
    )
    parser.add_argument(
        "--year",
        type=int,
        help="Inspect one reporting year.",
    )
    args = parser.parse_args()

    check_config()
    records = inventory_reports(year=args.year)
    print_inventory(records)
    ignored = [
        row for row in inventory_reports(year=args.year, include_unsupported=True)
        if row["extension"] not in SUPPORTED_EXTENSIONS
    ]
    print(f"\nUnsupported companion files excluded: {len(ignored)}")
    for row in ignored:
        print("  ", row["relative_path"])

    if not records:
        raise SystemExit(
            "\nNo matching Tabular Reports found. "
            "Check RAW_ROOT and the selected year."
        )