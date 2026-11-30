from collections import Counter, defaultdict
from datetime import timedelta
from math import fsum

from config import (
    COUNTER_MODULUS_KWH,
    ROLLOVER_DEMAND_REVIEW_LIMIT_KWH,
)
from year_preparation import prepare_year, order_by_source_rows


def selected_energy_field(report_type):
    """
    Keep the selected counter consistent throughout each meter's series.
    Do not reconstruct net Energy from Into minus Out.
    """
    return (
        "energy_net_kwh"
        if report_type == "IC / Cogen"
        else "energy_into_kwh"
    )


def same_span_demand(rows_by_time, start, end, minutes):
    """
    Estimate Energy from interval-ending Demand.

    Requires every expected Demand reading over the span.
    Clock-change spans and repeated times require separate review.
    """
    span_minutes = (end - start).total_seconds() / 60

    if span_minutes <= 0:
        return None

    intervals = span_minutes / minutes

    if not intervals.is_integer():
        return None

    # Do not turn a large data gap into a rollover support check.
    if intervals > 8:
        return None

    demand = []
    timestamp = start + timedelta(minutes=minutes)

    while timestamp <= end:
        candidates = rows_by_time.get(timestamp, [])

        if len(candidates) != 1:
            return None

        value = candidates[0]["measurements"].get("demand_kw")

        if value is None:
            return None

        demand.append(value)
        timestamp += timedelta(minutes=minutes)

    return fsum(demand) * minutes / 60


def review_counters(preparation):
    grouped = defaultdict(list)

    for row in order_by_source_rows(preparation["readings"]):
        grouped[
            (row["report_type"], row["meter_tag"])
        ].append(row)

    selected_decreases = []
    auxiliary_decreases = []
    negative_demand = []
    repeated_time_diagnostics = []

    for (report, meter), rows in sorted(grouped.items()):
        # Already ordered by original source-row constraints. Sorting by
        # (timestamp, occurrence) here would interleave a repeated hour.
        by_time = defaultdict(list)

        for row in rows:
            by_time[row["timestamp"]].append(row)

            value = row["measurements"].get("demand_kw")

            if value is not None and value < 0:
                negative_demand.append({
                    "meter": meter,
                    "timestamp": row["timestamp"],
                    "occurrence": row["timestamp_occurrence"],
                    "demand_kw": value,
                    "sources": row["measurement_sources"].get(
                        "demand_kw", []
                    ),
                })

        repeated_dates = {
            timestamp.date() for timestamp, copies in by_time.items()
            if len(copies) > 1
        }
        for row in rows:
            if row["timestamp"].date() in repeated_dates and row["timestamp"].hour <= 3:
                repeated_time_diagnostics.append({
                    "meter": meter,
                    "timestamp": row["timestamp"],
                    "occurrence": row["timestamp_occurrence"],
                    "source_sequence": row["source_sequence"],
                    "selected_counter": row["measurements"].get(selected_energy_field(report)),
                    "source_rows": row["contributing_source_rows"],
                })

        demand_minutes = 15 if report == "IC / Cogen" else 30
        normal_energy_minutes = 15 if report == "IC / Cogen" else 60
        field = selected_energy_field(report)

        numeric_rows = [
            row for row in rows
            if row["measurements"].get(field) is not None
        ]

        for previous, current in zip(numeric_rows, numeric_rows[1:]):
            previous_value = previous["measurements"][field]
            current_value = current["measurements"][field]
            raw_change = current_value - previous_value

            if raw_change >= 0:
                continue

            start = previous["timestamp"]
            end = current["timestamp"]

            # Same-span support is deliberately unavailable when
            # either counter endpoint has repeated clock labels.
            unambiguous = (
                len(by_time[start]) == 1
                and len(by_time[end]) == 1
            )

            demand_kwh = (
                same_span_demand(
                    by_time, start, end, demand_minutes
                )
                if unambiguous
                else None
            )

            span_minutes = (end - start).total_seconds() / 60
            normal_span = (
                unambiguous
                and span_minutes == normal_energy_minutes
            )

            hypothetical = raw_change + COUNTER_MODULUS_KWH

            difference = (
                hypothetical - demand_kwh
                if demand_kwh is not None
                else None
            )

            supported_candidate = (
                normal_span
                and COUNTER_MODULUS_KWH - 100_000
                    < previous_value < COUNTER_MODULUS_KWH
                and 0 <= current_value < 100_000
                and hypothetical > 0
                and demand_kwh is not None
                and demand_kwh > 0
                and abs(difference)
                    <= ROLLOVER_DEMAND_REVIEW_LIMIT_KWH
            )

            previous_out = previous["measurements"].get(
                "energy_out_kwh"
            )
            current_out = current["measurements"].get(
                "energy_out_kwh"
            )

            out_change = (
                current_out - previous_out
                if previous_out is not None
                and current_out is not None
                else None
            )

            if supported_candidate:
                status = "ROLLOVER_CANDIDATE_CHECKS_PASSED"

            elif (
                demand_kwh is not None
                and demand_kwh < 0
                and out_change is not None
                and out_change > 0
            ):
                status = "REVERSE_FLOW_INDICATORS"

            else:
                status = "COUNTER_DECREASE_REQUIRES_REVIEW"

            selected_decreases.append({
                "meter": meter,
                "field": field,
                "start": start,
                "end": end,
                "previous_occurrence": (
                    previous["timestamp_occurrence"]
                ),
                "current_occurrence": (
                    current["timestamp_occurrence"]
                ),
                "previous_counter": previous_value,
                "current_counter": current_value,
                "raw_change_kwh": raw_change,
                "hypothetical_plus_modulus_kwh": hypothetical,
                "demand_check_kwh": demand_kwh,
                "difference_kwh": difference,
                "out_change_kwh": out_change,
                "status": status,
                "opening_sources": (
                    previous["measurement_sources"].get(field, [])
                ),
                "closing_sources": (
                    current["measurement_sources"].get(field, [])
                ),
            })

        # Into/Out counters are separate evidence.
        # Their decreases do not create additional selected-counter
        # rollover corrections.
        for auxiliary_field in ("energy_into_kwh", "energy_out_kwh"):
            auxiliary_rows = [
                row for row in rows
                if row["measurements"].get(auxiliary_field) is not None
            ]

            for previous, current in zip(
                auxiliary_rows, auxiliary_rows[1:]
            ):
                first = previous["measurements"][auxiliary_field]
                last = current["measurements"][auxiliary_field]

                if last < first:
                    auxiliary_decreases.append({
                        "meter": meter,
                        "field": auxiliary_field,
                        "start": previous["timestamp"],
                        "end": current["timestamp"],
                        "previous_counter": first,
                        "current_counter": last,
                        "raw_change_kwh": last - first,
                        "closing_sources": (
                            current["measurement_sources"].get(
                                auxiliary_field, []
                            )
                        ),
                    })

    return {
        "year": preparation["year"],
        "selected_decreases": selected_decreases,
        "auxiliary_decreases": auxiliary_decreases,
        "negative_demand": negative_demand,
        "repeated_time_diagnostics": repeated_time_diagnostics,
    }


def formatted(value):
    return "UNAVAILABLE" if value is None else f"{value:,.6f}"


def print_review(result):
    print(f"\nCOUNTER REVIEW - {result['year']}")
    print(
        "Selected-counter decreases:",
        len(result["selected_decreases"]),
    )
    print(
        "Statuses:",
        dict(Counter(
            event["status"]
            for event in result["selected_decreases"]
        )),
    )

    for event in result["selected_decreases"]:
        print(
            f"\n{event['meter']} | {event['field']}\n"
            f"  {event['start']} → {event['end']}\n"
            f"  Previous counter: "
            f"{formatted(event['previous_counter'])}\n"
            f"  Current counter: "
            f"{formatted(event['current_counter'])}\n"
            f"  Raw change kWh: "
            f"{formatted(event['raw_change_kwh'])}\n"
            f"  Hypothetical +{COUNTER_MODULUS_KWH:,}: "
            f"{formatted(event['hypothetical_plus_modulus_kwh'])}\n"
            f"  Demand check kWh: "
            f"{formatted(event['demand_check_kwh'])}\n"
            f"  Difference kWh: "
            f"{formatted(event['difference_kwh'])}\n"
            f"  Status: {event['status']}"
        )

    print("\nREPEATED-TIME SOURCE SEQUENCE (00:00 THROUGH 03:59)")
    for row in result.get("repeated_time_diagnostics", []):
        print(
            f"{row['meter']} | {row['timestamp']} | occurrence "
            f"{row['occurrence']} | sequence {row['source_sequence']} | "
            f"counter {formatted(row['selected_counter'])} | "
            f"sources {row['source_rows']}"
        )
    print("Source order is preserved; no timezone or rollover is inferred from repeated labels.")
    print("\nSEPARATE INTO / OUT COUNTER DECREASES")

    if not result["auxiliary_decreases"]:
        print("None.")

    for event in result["auxiliary_decreases"]:
        print(
            f"{event['meter'].rsplit('.', 1)[-1]} | "
            f"{event['field']} | "
            f"{event['start']} → {event['end']} | "
            f"Change: {event['raw_change_kwh']:,.6f} kWh"
        )

    print("\nNEGATIVE DEMAND READINGS")

    for event in result["negative_demand"]:
        print(
            f"{event['meter'].rsplit('.', 1)[-1]} | "
            f"{event['timestamp']} | "
            f"{event['demand_kw']:,.6f} kW"
        )

    print(
        "\nCandidate checks use the notebook's 10-million-counter "
        "assumption and Demand review threshold."
    )
    print(
        "Passing those checks is supporting evidence, "
        "not independent confirmation of a physical rollover."
    )
    print("No corrections applied, totals calculated or files written.")


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="Review WinPM Energy-counter decreases."
    )
    parser.add_argument("--year", type=int, required=True)
    args = parser.parse_args()

    preparation = prepare_year(args.year)
    result = review_counters(preparation)
    print_review(result)