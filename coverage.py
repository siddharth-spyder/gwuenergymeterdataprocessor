from collections import defaultdict
from datetime import datetime, timedelta

from config import REPORT_METERS, EXPECTED_INTERVAL_MINUTES
from year_preparation import prepare_year


ENERGY_FIELDS = (
    "energy_into_kwh",
    "energy_out_kwh",
    "energy_total_kwh",
    "energy_net_kwh",
)


def month_bounds(year, month):
    start = datetime(year, month, 1)

    end = (
        datetime(year + 1, 1, 1)
        if month == 12
        else datetime(year, month + 1, 1)
    )

    return start, end


def nth_sunday(year, month, occurrence):
    first = datetime(year, month, 1)
    first_sunday = 1 + (6 - first.weekday()) % 7

    return datetime(
        year,
        month,
        first_sunday + 7 * (occurrence - 1),
    )


def expected_occurrences(year, month, minutes):
    """
    Use the clock-reference convention from the notebook.

    These are local clock labels, not timezone-aware timestamps.
    Unexpected observations remain visible for review.
    """
    start, end = month_bounds(year, month)
    step = timedelta(minutes=minutes)

    expected = set()
    timestamp = start + step

    while timestamp <= end:
        expected.add((timestamp, 1))
        timestamp += step

    # Spring: omit interval-ending labels after 02:00 through 03:00.
    if month == 3:
        spring = nth_sunday(year, 3, 2)
        timestamp = spring + timedelta(hours=2) + step

        while timestamp <= spring + timedelta(hours=3):
            expected.discard((timestamp, 1))
            timestamp += step

    # Autumn: retain a second occurrence of the repeated clock hour.
    if month == 11:
        autumn = nth_sunday(year, 11, 1)
        timestamp = autumn + timedelta(hours=1) + step

        while timestamp <= autumn + timedelta(hours=2):
            expected.add((timestamp, 2))
            timestamp += step

    return expected


def boundary_status(rows, field):
    numeric = [
        row["measurements"].get(field)
        for row in rows
        if row["measurements"].get(field) is not None
    ]

    if not numeric:
        return "UNAVAILABLE"

    if len(rows) != 1:
        return "REPEATED_BOUNDARY_REVIEW"

    return "AVAILABLE"


def check_coverage(preparation):
    year = preparation["year"]
    rows = preparation["readings"]
    year_start = datetime(year, 1, 1)

    by_meter_month = defaultdict(list)
    by_meter_time = defaultdict(list)
    observed_months = set()

    for row in rows:
        report = row["report_type"]
        meter = row["meter_tag"]
        timestamp = row["timestamp"]

        by_meter_time[(report, meter, timestamp)].append(row)

        # Opening midnight is a baseline, not a January interval.
        if timestamp <= year_start:
            continue

        interval_month = timestamp - timedelta(microseconds=1)

        if interval_month.year != year:
            continue

        observed_months.add(interval_month.month)

        by_meter_month[
            (report, meter, interval_month.month)
        ].append(row)

    if not observed_months:
        raise ValueError("No interval readings found in the selected year")

    last_month = max(observed_months)

    summaries = []
    missing_records = []
    unexpected_records = []
    boundaries = []

    for report, meters in REPORT_METERS.items():
        minutes = EXPECTED_INTERVAL_MINUTES[report]

        for month in range(1, last_month + 1):
            start, end = month_bounds(year, month)
            expected = expected_occurrences(year, month, minutes)

            for meter in meters:
                month_rows = by_meter_month[(report, meter, month)]

                actual = {
                    (
                        row["timestamp"],
                        row["timestamp_occurrence"],
                    )
                    for row in month_rows
                }

                if len(actual) != len(month_rows):
                    raise ValueError(
                        f"Duplicate prepared keys: {meter}, "
                        f"{year}-{month:02d}"
                    )

                missing = expected - actual
                unexpected = actual - expected

                demand_rows = [
                    row
                    for row in month_rows
                    if row["measurements"].get("demand_kw") is not None
                ]

                summaries.append({
                    "month": f"{year}-{month:02d}",
                    "report_type": report,
                    "meter_tag": meter,
                    "expected_timestamp_rows": len(expected),
                    "actual_timestamp_rows": len(actual),
                    "missing_timestamp_rows": len(missing),
                    "unexpected_timestamp_rows": len(unexpected),
                    "numeric_demand": len(demand_rows),
                    "blank_demand": len(month_rows) - len(demand_rows),
                    "zero_demand": sum(
                        row["measurements"]["demand_kw"] == 0
                        for row in demand_rows
                    ),
                    "negative_demand": sum(
                        row["measurements"]["demand_kw"] < 0
                        for row in demand_rows
                    ),
                    "numeric_energy_counts": {
                        field: sum(
                            row["measurements"].get(field) is not None
                            for row in month_rows
                        )
                        for field in ENERGY_FIELDS
                    },
                })

                for timestamp, occurrence in sorted(missing):
                    missing_records.append({
                        "report_type": report,
                        "meter_tag": meter,
                        "timestamp": timestamp,
                        "timestamp_occurrence": occurrence,
                    })

                for timestamp, occurrence in sorted(unexpected):
                    unexpected_records.append({
                        "report_type": report,
                        "meter_tag": meter,
                        "timestamp": timestamp,
                        "timestamp_occurrence": occurrence,
                    })

                # Inspect each Energy field without choosing or
                # reconstructing the counter used for calculations.
                for field in ENERGY_FIELDS:
                    opening_rows = by_meter_time[(report, meter, start)]
                    closing_rows = by_meter_time[(report, meter, end)]

                    boundaries.append({
                        "month": f"{year}-{month:02d}",
                        "meter_tag": meter,
                        "field": field,
                        "opening": boundary_status(opening_rows, field),
                        "closing": boundary_status(closing_rows, field),
                    })

    return {
        "year": year,
        "last_month": last_month,
        "monthly": summaries,
        "missing_timestamps": missing_records,
        "unexpected_timestamps": unexpected_records,
        "energy_boundaries": boundaries,
    }


def print_coverage(result):
    print(
        f"\nCOVERAGE: {result['year']}-01 through "
        f"{result['year']}-{result['last_month']:02d}"
    )
    print(f"Monthly meter checks: {len(result['monthly'])}")
    print(
        "Missing meter/time records:",
        f"{len(result['missing_timestamps']):,}",
    )
    print(
        "Unexpected meter/time records:",
        f"{len(result['unexpected_timestamps']):,}",
    )

    print("\nTIMESTAMP GAPS / UNEXPECTED TIMES")

    flagged = [
        row for row in result["monthly"]
        if row["missing_timestamp_rows"]
        or row["unexpected_timestamp_rows"]
    ]

    if not flagged:
        print("None under the notebook clock-reference convention.")

    for row in flagged:
        print(
            f"{row['month']} | "
            f"{row['meter_tag'].rsplit('.', 1)[-1]:10} | "
            f"Expected: {row['expected_timestamp_rows']:,} | "
            f"Found: {row['actual_timestamp_rows']:,} | "
            f"Missing: {row['missing_timestamp_rows']:,} | "
            f"Unexpected: {row['unexpected_timestamp_rows']:,}"
        )

    print("\nBLANK / NEGATIVE DEMAND")

    for row in result["monthly"]:
        if row["blank_demand"] or row["negative_demand"]:
            print(
                f"{row['month']} | "
                f"{row['meter_tag'].rsplit('.', 1)[-1]:10} | "
                f"Numeric: {row['numeric_demand']:,} | "
                f"Blank: {row['blank_demand']:,} | "
                f"Negative: {row['negative_demand']:,}"
            )

    print("\nENERGY FIELDS WITH READINGS BUT MISSING MONTH BOUNDARIES")

    boundary_lookup = {
        (row["month"], row["meter_tag"], row["field"]): row
        for row in result["energy_boundaries"]
    }

    flagged_boundaries = 0

    for row in result["monthly"]:
        for field, count in row["numeric_energy_counts"].items():
            if count == 0:
                continue

            boundary = boundary_lookup[
                (row["month"], row["meter_tag"], field)
            ]

            if (
                boundary["opening"] != "AVAILABLE"
                or boundary["closing"] != "AVAILABLE"
            ):
                flagged_boundaries += 1
                print(
                    f"{row['month']} | "
                    f"{row['meter_tag'].rsplit('.', 1)[-1]} | "
                    f"{field} | Opening: {boundary['opening']} | "
                    f"Closing: {boundary['closing']}"
                )

    if not flagged_boundaries:
        print("None.")

    print(
        "\nEnergy counters recorded less frequently than Demand "
        "are not automatically classified as missing."
    )
    print(
        "Clock-reference agreement does not independently establish "
        "the meter's timezone configuration."
    )
    print("No measurements filled, corrected or written to files.")


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="Check yearly WinPM measurement coverage."
    )
    parser.add_argument("--year", type=int, required=True)
    args = parser.parse_args()

    preparation = prepare_year(args.year)
    result = check_coverage(preparation)
    print_coverage(result)