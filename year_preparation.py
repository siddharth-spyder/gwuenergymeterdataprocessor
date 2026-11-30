from collections import Counter, defaultdict
import heapq
from datetime import datetime

from inventory import inventory_reports
from excel_reader import inspect_workbook
from measurement_reader import iter_measurement_rows


def source_key(reference):
    return (
        reference["source_file"],
        reference["source_sheet"],
        reference["source_excel_row"],
        reference["source_excel_column"],
    )


def order_by_source_rows(rows):
    """Order each meter using worksheet-row constraints, never counter size.

    Repeated clock labels keep their source sequence. Incompatible source
    sequences cause an error instead of choosing a source version.
    """
    grouped = defaultdict(list)
    for row in rows:
        grouped[(row["report_type"], row["meter_tag"])].append(row)
    ordered = []
    for meter, members in sorted(grouped.items()):
        members = sorted(members, key=lambda r: (
            r["timestamp"], r["timestamp_occurrence"]
        ))
        streams = defaultdict(dict)
        for index, row in enumerate(members):
            references = row["contributing_source_rows"]
            for reference in references:
                if isinstance(reference, dict):
                    file, sheet, excel_row = (
                        reference["source_file"], reference["source_sheet"],
                        reference["source_excel_row"],
                    )
                else:
                    file, sheet, excel_row = reference
                existing = streams[(file, sheet)].get(excel_row)
                if existing is not None and existing != index:
                    raise ValueError(f"Ambiguous worksheet row ordering: {meter}")
                streams[(file, sheet)][excel_row] = index
        edges = [set() for _ in members]
        degree = [0] * len(members)
        for stream in streams.values():
            indices = [index for _, index in sorted(stream.items())]
            for before, after in zip(indices, indices[1:]):
                if after not in edges[before]:
                    edges[before].add(after)
                    degree[after] += 1
        # A repeated label needs direct worksheet evidence linking all its
        # occurrences, not an invented order across disjoint source files.
        repeated = defaultdict(list)
        for index, row in enumerate(members):
            repeated[row["timestamp"]].append(index)
        for timestamp, indices in repeated.items():
            if len(indices) > 1 and not any(
                set(indices).issubset(set(stream.values()))
                for stream in streams.values()
            ):
                raise ValueError(
                    f"Repeated timestamp has no common worksheet sequence: "
                    f"{meter} {timestamp}. Review source occurrence alignment."
                )
        ready = [i for i, count in enumerate(degree) if count == 0]
        heapq.heapify(ready)
        sequence = []
        while ready:
            index = heapq.heappop(ready)
            sequence.append(members[index])
            for after in sorted(edges[index]):
                degree[after] -= 1
                if degree[after] == 0:
                    heapq.heappush(ready, after)
        if len(sequence) != len(members):
            raise ValueError(
                f"Source worksheets disagree on row sequence for {meter}. "
                "No ordering was selected automatically."
            )
        for position, row in enumerate(sequence):
            row["source_sequence"] = position
        ordered.extend(sequence)
    return ordered


def prepare_year(year):
    """
    Combine readings between January 1 midnight and the following
    January 1 midnight, inclusive.

    No fills, counter corrections or monthly calculations are applied.
    """
    start = datetime(year, 1, 1)
    end = datetime(year + 1, 1, 1)

    # Adjacent years can supply boundary evidence.
    records = [
        record
        for record in inventory_reports()
        if record["year"] == year
        or record["month"] in {
            f"{year - 1}-12",
            f"{year + 1}-01",
        }
    ]

    if not any(record["year"] == year for record in records):
        raise ValueError(f"No source reports found for {year}")

    combined = {}
    counts = Counter()
    conflicts = []
    errors = []

    for record in records:
        print(f"Reading: {record['relative_path']}")

        try:
            if record["issues"]:
                raise ValueError("; ".join(record["issues"]))

            sheets = [
                item
                for item in inspect_workbook(record)
                if item["header"] is not None
            ]

            if not sheets:
                raise ValueError("No Timestamp header found")

            for sheet_info in sheets:
                for item in iter_measurement_rows(record, sheet_info):
                    timestamp = item["timestamp"]

                    if not start <= timestamp <= end:
                        continue

                    counts["source_meter_rows"] += 1

                    key = (
                        item["report_type"],
                        item["meter_tag"],
                        timestamp,
                        item["timestamp_occurrence"],
                    )

                    if key not in combined:
                        combined[key] = {
                            "report_type": item["report_type"],
                            "meter_tag": item["meter_tag"],
                            "timestamp": timestamp,
                            "timestamp_occurrence": (
                                item["timestamp_occurrence"]
                            ),
                            "reading_role": (
                                "YEAR_START_BOUNDARY"
                                if timestamp == start
                                else "READING"
                            ),
                            "measurements": {},
                            "measurement_sources": {},
                            "contributing_source_rows": set(),
                        }

                    target = combined[key]

                    for field, incoming in item["measurements"].items():
                        reference = item["measurement_sources"][field]

                        target["contributing_source_rows"].add((
                            reference["source_file"],
                            reference["source_sheet"],
                            reference["source_excel_row"],
                        ))

                        # Preserve an explicit blank when no source
                        # has supplied a numeric value for this field.
                        target["measurements"].setdefault(field, None)
                        target["measurement_sources"].setdefault(field, [])

                        if incoming is None:
                            counts["blank_source_measurements"] += 1
                            continue

                        existing = target["measurements"][field]

                        if existing is None:
                            target["measurements"][field] = incoming
                            target["measurement_sources"][field] = [
                                reference
                            ]
                            counts["unique_numeric_measurements"] += 1

                        elif existing == incoming:
                            counts["matching_numeric_copies"] += 1

                            references = target["measurement_sources"][field]
                            existing_keys = {
                                source_key(source)
                                for source in references
                            }

                            if source_key(reference) not in existing_keys:
                                references.append(reference)

                        else:
                            counts["conflicting_numeric_copies"] += 1

                            if len(conflicts) < 20:
                                conflicts.append({
                                    "timestamp": str(timestamp),
                                    "occurrence": (
                                        item["timestamp_occurrence"]
                                    ),
                                    "meter": item["meter_tag"],
                                    "measurement": field,
                                    "existing_value": existing,
                                    "incoming_value": incoming,
                                    "existing_sources": (
                                        target["measurement_sources"][field]
                                    ),
                                    "incoming_source": reference,
                                })

        except Exception as error:
            errors.append({
                "file": record["relative_path"],
                "error": f"{type(error).__name__}: {error}",
            })

    if errors or counts["conflicting_numeric_copies"]:
        for error in errors:
            print("\nREAD ERROR:", error)

        for conflict in conflicts:
            print("\nVALUE CONFLICT:", conflict)

        raise ValueError(
            "Year preparation stopped: "
            f"{len(errors)} source-reading errors and "
            f"{counts['conflicting_numeric_copies']} "
            "conflicting numeric measurements. "
            "No source version was automatically chosen."
        )

    rows = order_by_source_rows(combined.values())

    # Convert source-row sets into stable lists for later CSV export.
    for row in rows:
        row["contributing_source_rows"] = [
            {
                "source_file": source_file,
                "source_sheet": source_sheet,
                "source_excel_row": excel_row,
            }
            for source_file, source_sheet, excel_row
            in sorted(row["contributing_source_rows"])
        ]

    return {
        "year": year,
        "readings": rows,
        "counts": dict(counts),
        "source_files_considered": len(records),
    }


def print_summary(preparation):
    rows = preparation["readings"]
    year = preparation["year"]
    start = datetime(year, 1, 1)
    end = datetime(year + 1, 1, 1)

    print(f"\nPrepared year: {year}")
    print(
        "Source files considered:",
        preparation["source_files_considered"],
    )
    print(f"Combined meter/time/occurrence rows: {len(rows):,}")
    print("Combination counts:", preparation["counts"])

    print("\nCombined rows by report group:")
    for report, count in sorted(Counter(
        row["report_type"] for row in rows
    ).items()):
        print(f"  {report}: {count:,}")

    print(
        "\nRows retaining repeated timestamp occurrences:",
        sum(row["timestamp_occurrence"] > 1 for row in rows),
    )

    print("\nJANUARY OPENING BOUNDARY")

    opening = [
        row for row in rows if row["timestamp"] == start
    ]

    if not opening:
        print(
            "  No January 1 midnight rows found. "
            "January Energy may lack its opening counter."
        )
    else:
        for row in opening:
            numeric_fields = [
                field
                for field, value in row["measurements"].items()
                if value is not None
            ]

            print(
                f"  {row['meter_tag']} | "
                f"Numeric fields: {', '.join(numeric_fields) or 'none'}"
            )

    print(
        "\nFollowing January 1 midnight rows:",
        sum(row["timestamp"] == end for row in rows),
    )

    print(
        "\nEqual numeric copies were combined; "
        "different values cause preparation to stop."
    )
    print(
        "Meter rows follow original worksheet-row constraints. "
        "Conflicting occurrence alignment requires review."
    )
    print(
        "No missing readings filled, no counter corrections applied, "
        "and no files written."
    )


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="Combine original readings for one WinPM year."
    )
    parser.add_argument("--year", type=int, required=True)
    args = parser.parse_args()

    preparation = prepare_year(args.year)
    print_summary(preparation)