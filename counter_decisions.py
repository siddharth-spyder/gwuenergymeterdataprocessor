from collections import Counter
import math

from config import (
    COUNTER_MODULUS_KWH,
    ROLLOVER_DEMAND_REVIEW_LIMIT_KWH,
)
from year_preparation import prepare_year
from counter_review import review_counters


def event_key(event):
    """Identify one selected-counter transition."""
    return (
        event["meter"],
        event["field"],
        event["start"],
        event["previous_occurrence"],
        event["end"],
        event["current_occurrence"],
    )


def make_counter_decisions(review):
    decisions = []
    corrections = {}
    unresolved = []
    seen = set()

    for event in review["selected_decreases"]:
        key = event_key(event)

        if key in seen:
            raise ValueError(f"Duplicate counter event: {key}")

        seen.add(key)
        status = event["status"]
        correction = 0.0

        if status == "ROLLOVER_CANDIDATE_CHECKS_PASSED":
            candidate = event["hypothetical_plus_modulus_kwh"]
            demand = event["demand_check_kwh"]

            # Recheck the numeric support before creating a correction.
            supported = (
                candidate is not None
                and demand is not None
                and math.isfinite(candidate)
                and math.isfinite(demand)
                and candidate > 0
                and demand > 0
                and COUNTER_MODULUS_KWH - 100_000
                    < event["previous_counter"] < COUNTER_MODULUS_KWH
                and 0 <= event["current_counter"] < 100_000
                and abs(candidate - demand)
                    <= ROLLOVER_DEMAND_REVIEW_LIMIT_KWH
            )

            if not supported:
                raise ValueError(
                    f"Rollover support changed or is invalid: {key}"
                )

            correction = float(COUNTER_MODULUS_KWH)
            calculation_status = "ROLLOVER_SUPPORTED"
            note = (
                "Apply the established counter-modulus correction. "
                "The counter-review stage confirmed an ordinary, "
                "unambiguous interval with complete Demand support."
            )

        elif status == "REVERSE_FLOW_INDICATORS":
            calculation_status = "REVERSE_FLOW_INDICATORS"
            note = (
                "Retain the signed selected-counter change. "
                "Negative same-span Demand and increasing Out Energy "
                "provide direction evidence; no rollover added."
            )

        else:
            calculation_status = "REQUIRES_REVIEW"
            note = (
                "No correction established. Withhold affected Energy periods "
                "until the counter event has been reviewed; unaffected periods may proceed."
            )
            unresolved.append(event)

        decision = {
            **event,
            "rollover_correction_kwh": correction,
            "corrected_change_kwh": (
                event["raw_change_kwh"] + correction
            ),
            "calculation_status": calculation_status,
            "decision_note": note,
        }

        decisions.append(decision)

        if correction:
            corrections[key] = correction

    return {
        "year": review["year"],
        "decisions": decisions,
        "corrections": corrections,
        "unresolved": unresolved,
        "ready_for_energy": not unresolved,
        # Preserve auxiliary evidence without creating extra corrections.
        "auxiliary_decreases": review["auxiliary_decreases"],
        "negative_demand": review["negative_demand"],
    }


def require_ready(decisions, allow_partial=False):
    if allow_partial:
        # Partial calculation must explicitly withhold unresolved periods.
        return
    if not decisions["ready_for_energy"]:
        raise ValueError(
            f"{len(decisions['unresolved'])} selected-counter "
            "events require review before calculating Energy."
        )


def print_decisions(result):
    print(f"\nCOUNTER DECISIONS - {result['year']}")
    print(
        "Statuses:",
        dict(Counter(
            event["calculation_status"]
            for event in result["decisions"]
        )),
    )
    print("Rollover corrections:", len(result["corrections"]))
    print(
        "Total counter-modulus adjustment:",
        f"{sum(result['corrections'].values()):,.3f} kWh",
    )
    print(
        "This adjustment repairs counter arithmetic; "
        "it is not additional generated or consumed Energy."
    )

    for event in result["decisions"]:
        print(
            f"\n{event['meter'].rsplit('.', 1)[-1]} | "
            f"{event['field']}\n"
            f"  {event['start']} → {event['end']}\n"
            f"  Raw change: {event['raw_change_kwh']:,.9f} kWh\n"
            f"  Correction: "
            f"{event['rollover_correction_kwh']:,.3f} kWh\n"
            f"  Corrected change: "
            f"{event['corrected_change_kwh']:,.9f} kWh\n"
            f"  Decision: {event['calculation_status']}"
        )

    print("\nAUXILIARY COUNTER EVIDENCE - NO EXTRA CORRECTIONS")

    for event in result["auxiliary_decreases"]:
        print(
            f"{event['meter'].rsplit('.', 1)[-1]} | "
            f"{event['field']} | {event['end']} | "
            f"Change: {event['raw_change_kwh']:.12e} kWh"
        )

    print(
        "\nReady for Energy calculations:",
        result["ready_for_energy"],
    )
    print(
        "Decisions prepared in memory. "
        "Original measurements and files are unchanged."
    )


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="Prepare supported WinPM counter decisions."
    )
    parser.add_argument("--year", type=int, required=True)
    args = parser.parse_args()

    preparation = prepare_year(args.year)
    review = review_counters(preparation)
    decisions = make_counter_decisions(review)

    print_decisions(decisions)
    require_ready(decisions)