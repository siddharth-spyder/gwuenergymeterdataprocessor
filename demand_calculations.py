from collections import defaultdict
from datetime import datetime, timedelta
from math import fsum

from config import (
    REPORT_METERS,
    DEMAND_GROUPS,
    EXPECTED_INTERVAL_MINUTES,
)
from coverage import expected_occurrences
from year_preparation import prepare_year


GROUP_REPORT = {
    "PEPCO": "IC / Cogen",
    "Cogen": "IC / Cogen",
    "Ross": "Ross Hall",
    "SEH": "SEH & Chiller",
    "Chillers": "SEH & Chiller",
}


def average(values):
    numeric = [value for value in values if value is not None]
    return fsum(numeric) / len(numeric) if numeric else None


def calculate_demand(preparation):
    year = preparation["year"]
    year_start = datetime(year, 1, 1)

    by_meter_month = defaultdict(list)
    by_interval = {}
    months_found = set()

    for row in preparation["readings"]:
        timestamp = row["timestamp"]

        # The opening midnight reading closes the previous year.
        if timestamp <= year_start:
            continue

        interval_date = timestamp - timedelta(microseconds=1)

        if interval_date.year != year:
            continue

        month = interval_date.month
        months_found.add(month)

        by_meter_month[
            (row["report_type"], row["meter_tag"], month)
        ].append(row)

        key = (timestamp, row["timestamp_occurrence"])
        interval = by_interval.setdefault(key, {})

        label = row["meter_tag"].rsplit(".", 1)[-1]

        if label in interval:
            raise ValueError(
                f"Duplicate prepared meter at {key}: {label}"
            )

        interval[label] = row["measurements"].get("demand_kw")

    if not months_found:
        raise ValueError("No Demand-period rows found")

    last_month = max(months_found)
    meter_monthly = []
    group_monthly = []
    group_interval_rows = defaultdict(list)

    # --------------------------------------------------------
    # Individual meter averages
    # --------------------------------------------------------
    for report, meters in REPORT_METERS.items():
        minutes = EXPECTED_INTERVAL_MINUTES[report]

        for month in range(1, last_month + 1):
            expected = expected_occurrences(year, month, minutes)

            for meter in meters:
                rows = by_meter_month[(report, meter, month)]

                values = [
                    row["measurements"].get("demand_kw")
                    for row in rows
                ]
                numeric = [
                    value for value in values if value is not None
                ]

                numeric_keys = {
                    (
                        row["timestamp"],
                        row["timestamp_occurrence"],
                    )
                    for row in rows
                    if row["measurements"].get("demand_kw") is not None
                }

                meter_monthly.append({
                    "year": year,
                    "month": f"{year}-{month:02d}",
                    "report_type": report,
                    "meter_tag": meter,
                    "average_kw": average(values),
                    "peak_kw": max(numeric) if numeric else None,
                    "numeric_readings": len(numeric),
                    "blank_readings": len(values) - len(numeric),
                    "expected_readings": len(expected),
                    "missing_numeric_reference_readings": len(
                        expected - numeric_keys
                    ),
                    "unexpected_numeric_readings": len(
                        numeric_keys - expected
                    ),
                })

    # --------------------------------------------------------
    # Build group totals at matching timestamp occurrences
    # --------------------------------------------------------
    for (timestamp, occurrence), interval in sorted(by_interval.items()):
        month = (
            timestamp - timedelta(microseconds=1)
        ).month

        for group, members in DEMAND_GROUPS.items():
            # Do not create feeder observations at IC-only timestamps.
            if not any(member in interval for member in members):
                continue

            values = [interval.get(member) for member in members]
            available = [
                value for value in values if value is not None
            ]
            complete = len(available) == len(members)

            group_interval_rows[(group, month)].append({
                "timestamp": timestamp,
                "timestamp_occurrence": occurrence,
                "available_kw": (
                    fsum(available) if available else None
                ),
                "complete_kw": (
                    fsum(available) if complete else None
                ),
                "available_meter_count": len(available),
                "required_meter_count": len(members),
            })

    # --------------------------------------------------------
    # Average timestamp-level group totals
    # --------------------------------------------------------
    for group in DEMAND_GROUPS:
        report = GROUP_REPORT[group]
        minutes = EXPECTED_INTERVAL_MINUTES[report]

        for month in range(1, last_month + 1):
            expected = expected_occurrences(year, month, minutes)
            rows = group_interval_rows[(group, month)]

            available_rows = [
                row for row in rows
                if row["available_kw"] is not None
            ]
            complete_rows = [
                row for row in rows
                if row["complete_kw"] is not None
            ]

            complete_keys = {
                (
                    row["timestamp"],
                    row["timestamp_occurrence"],
                )
                for row in complete_rows
            }

            partial_count = (
                len(available_rows) - len(complete_rows)
            )

            if not available_rows:
                status = "NO_DEMAND_DATA"
            elif partial_count:
                status = "PARTIAL_FEEDER_SUBTOTALS"
            elif expected - complete_keys or complete_keys - expected:
                status = "INCOMPLETE_TIME_COVERAGE"
            else:
                status = "COMPLETE_REFERENCE_COVERAGE"

            group_monthly.append({
                "year": year,
                "month": f"{year}-{month:02d}",
                "group": group,
                "complete_average_kw": average([
                    row["complete_kw"] for row in rows
                ]),
                "available_feeder_average_kw": average([
                    row["available_kw"] for row in rows
                ]),
                "complete_intervals": len(complete_rows),
                "partial_intervals": partial_count,
                "expected_intervals": len(expected),
                "status": status,
            })

    return {
        "year": year,
        "meter_monthly": meter_monthly,
        "group_monthly": group_monthly,
        "group_intervals": dict(group_interval_rows),
    }


def number(value):
    return "UNAVAILABLE" if value is None else f"{value:,.3f}"


def print_demand(result):
    print(f"\nDEMAND CALCULATIONS — {result['year']}")
    print("Monthly meter results:", len(result["meter_monthly"]))
    print("Monthly group results:", len(result["group_monthly"]))

    print("\nMONTHLY GROUP AVERAGES")

    for row in sorted(
        result["group_monthly"],
        key=lambda item: (item["month"], item["group"]),
    ):
        print(
            f"{row['month']} | {row['group']:9} | "
            f"Complete kW: "
            f"{number(row['complete_average_kw']):>12} | "
            f"Available kW: "
            f"{number(row['available_feeder_average_kw']):>12} | "
            f"Complete intervals: "
            f"{row['complete_intervals']}/{row['expected_intervals']} | "
            f"{row['status']}"
        )

    print(
        "\nComplete averages require every constituent meter "
        "at the same timestamp occurrence."
    )
    print(
        "Available-feeder averages can be partial and must "
        "remain labelled as such in reports."
    )
    print(
        "These are averages of recorded kW values, not kWh "
        "and not sums of monthly kW readings."
    )
    print(
        "No missing values filled and no files written."
    )


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="Calculate monthly WinPM Demand averages."
    )
    parser.add_argument("--year", type=int, required=True)
    args = parser.parse_args()

    preparation = prepare_year(args.year)
    result = calculate_demand(preparation)
    print_demand(result)