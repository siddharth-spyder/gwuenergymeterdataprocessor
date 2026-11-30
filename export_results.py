import csv
import json
from datetime import date, datetime
from pathlib import Path

from config import OUTPUT_ROOT
from year_preparation import prepare_year
from coverage import check_coverage
from counter_review import review_counters, selected_energy_field
from counter_decisions import (
    make_counter_decisions,
    require_ready,
)
from energy_calculations import calculate_energy
from demand_calculations import calculate_demand


def serialize(value):
    """Keep missing values blank and nested evidence as JSON."""
    if value is None:
        return ""

    if isinstance(value, datetime):
        return value.isoformat(sep=" ")

    if isinstance(value, date):
        return value.isoformat()

    if isinstance(value, (dict, list, tuple)):
        return json.dumps(
            value,
            ensure_ascii=False,
            sort_keys=True,
            default=lambda item: (
                item.isoformat()
                if isinstance(item, (datetime, date))
                else str(item)
            ),
        )

    return str(value)


def save_checked_csv(path, rows, empty_fields):
    """
    Save and compare every serialized cell against its input.
    An empty table still receives column headers.
    """
    fields = (
        list(dict.fromkeys(
            key for row in rows for key in row
        ))
        if rows
        else list(empty_fields)
    )

    temporary = path.with_suffix(".tmp.csv")

    try:
        with temporary.open(
            "w",
            newline="",
            encoding="utf-8-sig",
        ) as handle:
            writer = csv.DictWriter(handle, fieldnames=fields)
            writer.writeheader()

            for row in rows:
                writer.writerow({
                    field: serialize(row.get(field))
                    for field in fields
                })

        with temporary.open(
            newline="",
            encoding="utf-8-sig",
        ) as handle:
            reader = csv.DictReader(handle)

            if reader.fieldnames != fields:
                raise ValueError(f"Header verification failed: {path.name}")

            for index, expected_row in enumerate(rows, start=1):
                actual = next(reader, None)

                expected = {
                    field: serialize(expected_row.get(field))
                    for field in fields
                }

                if actual != expected:
                    raise ValueError(
                        f"CSV verification failed: "
                        f"{path.name}, data row {index}"
                    )

            if next(reader, None) is not None:
                raise ValueError(f"Unexpected extra rows: {path.name}")

        temporary.replace(path)

    finally:
        if temporary.exists():
            temporary.unlink()

    print(f"Verified: {path.name} | {len(rows):,} rows")

    return {
        "file": path.name,
        "rows": len(rows),
        "verified": True,
    }


def flatten_readings(preparation):
    flattened = []

    for row in preparation["readings"]:
        flattened.append({
            "report_type": row["report_type"],
            "meter_tag": row["meter_tag"],
            "timestamp": row["timestamp"],
            "timestamp_occurrence": row["timestamp_occurrence"],
            "reading_role": row["reading_role"],
            "calculation_energy": selected_energy_field(
                row["report_type"]
            ),
            **row["measurements"],
            "measurement_sources": row["measurement_sources"],
            "contributing_source_rows": (
                row["contributing_source_rows"]
            ),
        })

    return flattened


def export_year(year, run_folder=None):
    # Read original sources once, then share the prepared data.
    preparation = prepare_year(year)

    print("\nChecking coverage...")
    coverage = check_coverage(preparation)

    print("Reviewing counters...")
    review = review_counters(preparation)
    decisions = make_counter_decisions(review)
    require_ready(decisions, allow_partial=True)

    if decisions["unresolved"]:
        print(f"Partial results: {len(decisions['unresolved'])} unresolved counter events. Affected Energy periods will be blank.")
    print("Calculating Energy...")
    energy = calculate_energy(preparation, decisions)

    print("Calculating Demand...")
    demand = calculate_demand(preparation)

    # Preserve incomplete-data results, but stop unexplained
    # arithmetic or correction-boundary failures.
    blocking = [
        row for row in energy["monthly"]
        if row["reconciliation_status"] in {
            "DIFFERENCE_REQUIRES_REVIEW",
            "CORRECTION_BOUNDARY_REQUIRES_REVIEW",
        }
    ]

    if blocking:
        raise ValueError(
            "Monthly Energy results require review before export: "
            + repr(blocking[:5])
        )

    if run_folder is None:
        run_folder = (
            Path(OUTPUT_ROOT)
            / str(year)
            / datetime.now().strftime("run_%Y%m%d_%H%M%S_%f")
        )
        run_folder.mkdir(parents=True, exist_ok=False)

    else:
        run_folder = Path(run_folder).resolve()

        if not run_folder.is_dir():
            raise FileNotFoundError(run_folder)

        if any(run_folder.iterdir()):
            raise ValueError(
                "The supplied staging folder must be empty."
            )

    status_path = run_folder / "run_status.json"

    def write_status(status, **details):
        status_path.write_text(
            json.dumps(
                {
                    "year": year,
                    "status": status,
                    **details,
                },
                indent=2,
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )

    write_status("EXPORTING")
    manifest = []

    try:
        tables = [
            (
                "review_issues",
                [event for event in decisions["decisions"]
                 if event["calculation_status"] == "REQUIRES_REVIEW"],
                ["meter", "field", "start", "end", "raw_change_kwh", "decision_note"],
            ),
            (
                "readings",
                flatten_readings(preparation),
                ["timestamp", "meter_tag", "timestamp_occurrence"],
            ),
            (
                "coverage",
                coverage["monthly"],
                ["month", "meter_tag"],
            ),
            (
                "missing_timestamps",
                coverage["missing_timestamps"],
                ["report_type", "meter_tag", "timestamp",
                 "timestamp_occurrence"],
            ),
            (
                "unexpected_timestamps",
                coverage["unexpected_timestamps"],
                ["report_type", "meter_tag", "timestamp",
                 "timestamp_occurrence"],
            ),
            (
                "energy_boundaries",
                coverage["energy_boundaries"],
                ["month", "meter_tag", "field", "opening", "closing"],
            ),
            (
                "counter_decisions",
                decisions["decisions"],
                ["meter", "field", "start", "end",
                 "rollover_correction_kwh", "calculation_status"],
            ),
            (
                "auxiliary_counter_decreases",
                review["auxiliary_decreases"],
                ["meter", "field", "start", "end", "raw_change_kwh"],
            ),
            (
                "negative_demand",
                review["negative_demand"],
                ["meter", "timestamp", "occurrence", "demand_kw"],
            ),
            (
                "energy_daily",
                energy["daily"],
                ["date", "meter_tag", "usage_kwh"],
            ),
            (
                "energy_monthly",
                energy["monthly"],
                ["month", "meter_tag", "usage_kwh"],
            ),
            (
                "demand_meter_monthly",
                demand["meter_monthly"],
                ["month", "meter_tag", "average_kw"],
            ),
            (
                "demand_group_monthly",
                demand["group_monthly"],
                ["month", "group", "complete_average_kw",
                 "available_feeder_average_kw", "status"],
            ),
        ]

        for name, rows, empty_fields in tables:
            path = run_folder / f"winpm_{year}_{name}.csv"

            manifest.append(
                save_checked_csv(path, rows, empty_fields)
            )

        write_status(
            "CSV_EXPORT_VERIFIED",
            files=manifest,
            unresolved_counter_events=len(decisions["unresolved"]),
            result_quality=("PARTIAL_REQUIRES_REVIEW" if decisions["unresolved"] else "NO_UNRESOLVED_COUNTER_EVENTS"),
            notes=[
                "CSV verification confirms saved values match "
                "the calculated in-memory results.",
                "Raw readings are retained without replacement.",
                "Counter corrections are recorded separately.",
                "Readings CSV does not yet contain adjusted "
                "cumulative counters or corrected interval columns.",
                "Excel workbooks and charts have not been generated.",
                "Coverage and source-quality limitations still apply.",
            ],
        )

    except Exception as error:
        write_status(
            "FAILED",
            error=f"{type(error).__name__}: {error}",
            completed_files=manifest,
        )
        raise

    print(f"\nCSV files verified: {len(manifest)}")
    print(f"\nResults folder:\n{run_folder}")
    print("\nExisting outputs and original source files were not replaced.")

    return run_folder


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="Calculate and export checked WinPM CSV results."
    )
    parser.add_argument("--year", type=int, required=True)
    args = parser.parse_args()

    export_year(args.year)