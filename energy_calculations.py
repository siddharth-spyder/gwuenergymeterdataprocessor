from collections import Counter, defaultdict
from datetime import datetime, timedelta
from math import fsum, isclose

from config import REPORT_METERS
from coverage import month_bounds
from year_preparation import prepare_year
from counter_review import review_counters, selected_energy_field
from counter_decisions import make_counter_decisions, require_ready


def read_boundary(rows_by_time, timestamp, field):
    candidates = rows_by_time.get(timestamp, [])

    if len(candidates) != 1:
        return None, (
            "MISSING"
            if not candidates
            else "REPEATED_BOUNDARY_REVIEW"
        )

    value = candidates[0]["measurements"].get(field)

    return (
        (value, "AVAILABLE")
        if value is not None
        else (None, "BLANK")
    )


def calculate_period(rows_by_time, period_rows, events, start, end, field):
    opening, opening_status = read_boundary(
        rows_by_time, start, field
    )
    closing, closing_status = read_boundary(
        rows_by_time, end, field
    )

    numeric_count = sum(
        row["measurements"].get(field) is not None
        for row in period_rows
    )

    # A correction transition must lie wholly within the period.
    # Otherwise its assignment needs explicit review.
    crossing = [
        event
        for event in events
        if event["rollover_correction_kwh"]
        and event["start"] < end
        and event["end"] > start
        and not (
            start <= event["start"]
            and event["end"] <= end
        )
    ]

    applicable = [
        event
        for event in events
        if start <= event["start"]
        and start < event["end"] <= end
    ]

    correction = fsum(
        event["rollover_correction_kwh"]
        for event in applicable
    )

    raw_change = (
        closing - opening
        if opening is not None and closing is not None
        else None
    )

    unresolved = [
        event for event in events
        if event.get("calculation_status") == "REQUIRES_REVIEW"
        and event.get("review_start", event["start"]) < end
        and event.get("review_end", event["end"]) > start
    ]

    if unresolved:
        usage = None
        status = "COUNTER_EVENT_REQUIRES_REVIEW"

    elif crossing:
        usage = None
        status = "CORRECTION_BOUNDARY_REQUIRES_REVIEW"

    elif raw_change is not None:
        usage = raw_change + correction
        status = "CALCULATED"

    elif (
        numeric_count == 0
        and opening is None
        and closing is None
    ):
        usage = None
        status = "NO_ENERGY_DATA"

    else:
        usage = None
        status = "MISSING_BOUNDARY"

    return {
        "start": start,
        "end": end,
        "energy_field": field,
        "opening_counter_kwh": opening,
        "closing_counter_kwh": closing,
        "opening_status": opening_status,
        "closing_status": closing_status,
        "numeric_energy_readings": numeric_count,
        "raw_counter_change_kwh": raw_change,
        "rollover_correction_kwh": correction,
        "usage_kwh": usage,
        "energy_status": status,
        "unresolved_counter_events": len(unresolved),
        "review_notes": (
            "Energy withheld: unresolved selected-counter event or adjacent "
            "counter observation. No Demand estimate substituted."
            if unresolved else ""
        ),
    }


def calculate_energy(preparation, decisions):
    require_ready(decisions, allow_partial=True)

    year = preparation["year"]

    if decisions["year"] != year:
        raise ValueError("Preparation and counter-decision years differ")

    start_of_year = datetime(year, 1, 1)
    grouped = defaultdict(list)
    months_found = set()

    for row in preparation["readings"]:
        grouped[
            (row["report_type"], row["meter_tag"])
        ].append(row)

        if row["timestamp"] > start_of_year:
            interval_date = (
                row["timestamp"] - timedelta(microseconds=1)
            )

            if interval_date.year == year:
                months_found.add(interval_date.month)

    if not months_found:
        raise ValueError("No interval readings found")

    last_month = max(months_found)

    events_by_meter = defaultdict(list)

    for event in decisions["decisions"]:
        events_by_meter[
            (event["meter"], event["field"])
        ].append(event)

    daily_results = []
    monthly_results = []

    for report, meters in REPORT_METERS.items():
        field = selected_energy_field(report)

        for meter in meters:
            rows = grouped[(report, meter)]
            by_time = defaultdict(list)
            by_day = defaultdict(list)
            by_month = defaultdict(list)

            for row in rows:
                timestamp = row["timestamp"]
                by_time[timestamp].append(row)

                if timestamp <= start_of_year:
                    continue

                interval_date = (
                    timestamp - timedelta(microseconds=1)
                )

                if interval_date.year != year:
                    continue

                by_day[interval_date.date()].append(row)
                by_month[interval_date.month].append(row)

            events = [dict(event) for event in events_by_meter[(meter, field)]]
            # Either endpoint of a decrease can be suspect. Include adjacent
            # observations so a spike before the decrease is not overlooked.
            numeric_times = sorted(set(
                row["timestamp"] for row in rows
                if row["measurements"].get(field) is not None
            ))
            for event in events:
                if event.get("calculation_status") == "REQUIRES_REVIEW":
                    before = [time for time in numeric_times if time < event["start"]]
                    after = [time for time in numeric_times if time > event["end"]]
                    event["review_start"] = before[-1] if before else event["start"]
                    event["review_end"] = after[0] if after else event["end"]

            for month in range(1, last_month + 1):
                month_start, month_end = month_bounds(year, month)
                month_daily = []
                day_start = month_start

                while day_start < month_end:
                    day_end = day_start + timedelta(days=1)

                    result = calculate_period(
                        by_time,
                        by_day[day_start.date()],
                        events,
                        day_start,
                        day_end,
                        field,
                    )

                    result.update({
                        "year": year,
                        "date": day_start.date().isoformat(),
                        "month": f"{year}-{month:02d}",
                        "report_type": report,
                        "meter_tag": meter,
                    })

                    daily_results.append(result)
                    month_daily.append(result)
                    day_start = day_end

                monthly = calculate_period(
                    by_time,
                    by_month[month],
                    events,
                    month_start,
                    month_end,
                    field,
                )

                available_daily = [
                    row["usage_kwh"]
                    for row in month_daily
                    if row["usage_kwh"] is not None
                ]

                daily_sum = (
                    fsum(available_daily)
                    if available_daily
                    else None
                )

                complete_days = (
                    len(available_daily) == len(month_daily)
                )

                difference = (
                    daily_sum - monthly["usage_kwh"]
                    if complete_days
                    and monthly["usage_kwh"] is not None
                    else None
                )

                if monthly["energy_status"] == "NO_ENERGY_DATA":
                    reconciliation = "NO_ENERGY_DATA"

                elif monthly["usage_kwh"] is None:
                    reconciliation = (
                        "MISSING_MONTH_BOUNDARY"
                        if monthly["energy_status"] == "MISSING_BOUNDARY"
                        else monthly["energy_status"]
                    )

                elif not complete_days:
                    reconciliation = "INCOMPLETE_DAILY_TOTAL"

                elif isclose(
                    difference,
                    0.0,
                    rel_tol=0.0,
                    abs_tol=1e-6,
                ):
                    reconciliation = "MATCH"

                else:
                    reconciliation = "DIFFERENCE_REQUIRES_REVIEW"

                monthly.update({
                    "year": year,
                    "month": f"{year}-{month:02d}",
                    "report_type": report,
                    "meter_tag": meter,
                    "available_energy_days": len(available_daily),
                    "expected_days": len(month_daily),
                    "available_daily_sum_kwh": daily_sum,
                    "daily_minus_monthly_kwh": difference,
                    "reconciliation_status": reconciliation,
                })

                monthly_results.append(monthly)

    return {
        "year": year,
        "daily": daily_results,
        "monthly": monthly_results,
    }


def number(value):
    return "UNAVAILABLE" if value is None else f"{value:,.6f}"


def print_energy(result):
    print(f"\nENERGY CALCULATIONS - {result['year']}")
    print("Daily meter results:", len(result["daily"]))
    print("Monthly meter results:", len(result["monthly"]))

    print(
        "\nMonthly reconciliation:",
        dict(Counter(
            row["reconciliation_status"]
            for row in result["monthly"]
        )),
    )

    print("\nMONTHLY ENERGY - IC / COGEN")

    for row in sorted(
        result["monthly"],
        key=lambda item: (item["month"], item["meter_tag"]),
    ):
        if row["report_type"] != "IC / Cogen":
            continue

        print(
            f"{row['month']} | "
            f"{row['meter_tag'].rsplit('.', 1)[-1]:10} | "
            f"kWh: {number(row['usage_kwh']):>18} | "
            f"Daily results: "
            f"{row['available_energy_days']}/{row['expected_days']} | "
            f"{row['reconciliation_status']}"
        )

    print("\nOTHER MONTHLY RESULTS REQUIRING ATTENTION")

    for row in result["monthly"]:
        if (
            row["report_type"] != "IC / Cogen"
            and row["reconciliation_status"]
            not in {"MATCH", "NO_ENERGY_DATA"}
        ):
            print(
                f"{row['month']} | "
                f"{row['meter_tag'].rsplit('.', 1)[-1]} | "
                f"{row['reconciliation_status']}"
            )

    print(
        "\nNO-ENERGY-DATA MONTHS BY METER:",
        dict(Counter(
            row["meter_tag"].rsplit(".", 1)[-1]
            for row in result["monthly"]
            if row["reconciliation_status"] == "NO_ENERGY_DATA"
        )),
    )

    print(
        "\nMATCH checks daily/monthly arithmetic. "
        "It does not establish complete interval-reading coverage."
    )
    print(
        "Incomplete daily sums are not substituted for monthly Energy."
    )
    print("No source measurements or files changed.")


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="Calculate daily and monthly WinPM Energy."
    )
    parser.add_argument("--year", type=int, required=True)
    args = parser.parse_args()

    preparation = prepare_year(args.year)
    review = review_counters(preparation)
    decisions = make_counter_decisions(review)

    results = calculate_energy(preparation, decisions)
    print_energy(results)