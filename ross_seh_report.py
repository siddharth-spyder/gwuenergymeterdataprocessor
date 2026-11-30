from pathlib import Path
from copy import copy
from collections import defaultdict
from datetime import datetime, timedelta
from math import fsum, isclose
import calendar
import csv
import json
from chart_formatting import format_report_charts
from openpyxl import Workbook, load_workbook
from openpyxl.chart import LineChart, BarChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment
from openpyxl.worksheet.views import Selection


SHEETS = [
    "kW", "kW-Monthly", "kW-DailyPivot", "kW-MonthlyPivot"
]

FEEDERS = ["F02", "F06", "F07", "F09", "F10", "F01", "F11", "F05", "F08"]

GROUPS = {
    "Ross": ["F02", "F06", "F07", "F09", "F10"],
    "SEH": ["F01", "F11"],
    "Chillers": ["F05", "F08"],
}

COLUMNS = [
    "F02", "F06", "F07", "F09", "F10", "Ross",
    "F01", "F11", "SEH",
    "F05", "F08", "Chillers", "Combined",
]


def numeric(value):
    return None if value in ("", None) else float(value)


def average(values):
    values = [value for value in values if value is not None]
    return fsum(values) / len(values) if values else None


def available_sum(values):
    values = [value for value in values if value is not None]
    return fsum(values) if values else None


def read_csv(folder, year, name):
    with (folder / f"winpm_{year}_{name}.csv").open(
        newline="", encoding="utf-8-sig"
    ) as handle:
        return list(csv.DictReader(handle))


def build_ross_report(run_folder, template_path):
    run_folder = Path(run_folder).resolve()
    template_path = Path(template_path).resolve()

    status = json.loads(
        (run_folder / "run_status.json").read_text(encoding="utf-8")
    )

    if status["status"] != "CSV_EXPORT_VERIFIED":
        raise ValueError("Select a verified CSV run.")

    year = int(status["year"])
    readings = read_csv(run_folder, year, "readings")
    coverage = read_csv(run_folder, year, "coverage")
    group_results = read_csv(run_folder, year, "demand_group_monthly")

    coverage_lookup = {
        (row["month"], row["meter_tag"].rsplit(".", 1)[-1]): row
        for row in coverage
        if row["report_type"] != "IC / Cogen"
    }

    group_lookup = {
        (row["month"], row["group"]): row
        for row in group_results
        if row["group"] in GROUPS
    }

    months_present = sorted({
        row["month"] for row in group_results
        if row["group"] in GROUPS
    })

    if not months_present:
        raise ValueError("No Ross/SEH monthly results found.")

    intervals = {}

    for row in readings:
        if row["report_type"] == "IC / Cogen":
            continue

        feeder = row["meter_tag"].rsplit(".", 1)[-1]

        if feeder not in FEEDERS:
            raise ValueError(f"Unexpected feeder: {feeder}")

        timestamp = datetime.fromisoformat(row["timestamp"])
        occurrence = int(row["timestamp_occurrence"])
        item = intervals.setdefault((timestamp, occurrence), {})

        if feeder in item:
            raise ValueError(f"Duplicate interval/feeder: {timestamp}, {feeder}")

        item[feeder] = numeric(row.get("demand_kw"))

    by_month = defaultdict(list)
    by_day = defaultdict(list)
    detail = []

    for (timestamp, occurrence), feeders in sorted(intervals.items()):
        record = {feeder: feeders.get(feeder) for feeder in FEEDERS}

        for group, members in GROUPS.items():
            record[group] = available_sum([
                record[feeder] for feeder in members
            ])

        record["Combined"] = available_sum([
            record[feeder] for feeder in FEEDERS
        ])

        detail.append((timestamp, occurrence, record))

        if timestamp <= datetime(year, 1, 1):
            continue

        ending_period = timestamp - timedelta(microseconds=1)

        if ending_period.year != year:
            continue

        by_month[ending_period.strftime("%Y-%m")].append(record)
        by_day[ending_period.date()].append(record)

    monthly = {
        f"{year}-{month:02d}": {
            column: average([
                row[column]
                for row in by_month[f"{year}-{month:02d}"]
            ])
            for column in COLUMNS
        }
        for month in range(1, 13)
    }

    period_records = [
        row for records in by_month.values() for row in records
    ]

    annual = {
        column: average([row[column] for row in period_records])
        for column in COLUMNS
    }

    # Ensure group averages agree with exported calculations.
    for month in months_present:
        for group in GROUPS:
            expected = numeric(
                group_lookup[(month, group)]["available_feeder_average_kw"]
            )
            actual = monthly[month][group]

            if not (
                (expected is None and actual is None)
                or (
                    expected is not None
                    and actual is not None
                    and isclose(expected, actual, rel_tol=1e-12, abs_tol=1e-6)
                )
            ):
                raise ValueError(f"Group average differs: {month}, {group}")

    template = load_workbook(template_path, read_only=False)
    book = Workbook()
    book.remove(book.active)

    try:
        for name in SHEETS:
            if name not in template.sheetnames:
                raise ValueError(f"Template sheet missing: {name}")

            source = template[name]
            target = book.create_sheet(name)
            header_rows = 5 if name in {"kW", "kW-Monthly"} else 3

            for row in source.iter_rows(
                min_row=1, max_row=header_rows, max_col=19
            ):
                for original in row:
                    if original.__class__.__name__ == "MergedCell":
                        continue
                    cell = target.cell(original.row, original.column)
                    cell.value = original.value
                    cell.font = copy(original.font)
                    cell.fill = copy(original.fill)
                    cell.border = copy(original.border)
                    cell.alignment = copy(original.alignment)
                    cell.number_format = original.number_format
                    cell.protection = copy(original.protection)

            for column in range(1, 20):
                letter = target.cell(1, column).column_letter
                target.column_dimensions[letter].width = 16

            target.column_dimensions["A"].width = 22
            target.column_dimensions["C"].width = 24
            target.sheet_view.selection = [
                Selection(activeCell="A1", sqref="A1")
            ]

    finally:
        template.close()

    def write(name, row_number, values):
        sheet = book[name]

        for column, value in enumerate(values, 1):
            cell = sheet.cell(row_number, column)
            cell.value = value
            cell.number_format = "#,##0.000"

            if name in {"kW", "kW-Monthly"} and 4 <= column <= 16:
                cell.fill = copy(sheet.cell(5, column).fill)

    kw = book["kW"]
    mon = book["kW-Monthly"]
    day = book["kW-DailyPivot"]
    pivot = book["kW-MonthlyPivot"]

    explanation = (
        "Group figures are available-feeder subtotals. "
        "Missing feeders are excluded, not replaced by zero. "
        "Monthly and daily figures are average kW, not Energy."
    )

    for sheet in [kw, mon]:
        sheet["A1"] = f"Ross and SEH Demand (kW) - {year}"
        sheet["A2"] = explanation
        sheet["A2"].alignment = Alignment(wrap_text=True)
        sheet.row_dimensions[2].height = 45
        sheet["R5"] = "Ross + 50% chillers"
        sheet["S5"] = "SEH + 50% chillers"

        for column, label in enumerate(COLUMNS, 4):
            sheet.cell(5, column).value = (
                f"{label} (available)"
                if label in {"Ross", "SEH", "Chillers", "Combined"}
                else label.replace("F0", "F")
            )

    kw["C5"] = "Recorded time"
    kw["T5"] = "Timestamp occurrence"

    for row_number, (timestamp, occurrence, record) in enumerate(detail, 6):
        ending_period = timestamp - timedelta(microseconds=1)

        write("kW", row_number, [
            ending_period.replace(
                day=1, hour=0, minute=0, second=0, microsecond=0
            ),
            timestamp.replace(hour=0, minute=0, second=0, microsecond=0),
            timestamp.time(),
            *[record[column] for column in COLUMNS],
        ])

        kw.cell(row_number, 1).number_format = "mmm-yyyy"
        kw.cell(row_number, 2).number_format = "mm/dd/yyyy"
        kw.cell(row_number, 3).number_format = "hh:mm"
        kw.cell(row_number, 20, occurrence)

    kw.auto_filter.ref = f"A5:T{len(detail) + 5}"
    mon["A1"] = f"Ross and SEH Monthly Average Demand (kW) - {year}"
    mon["C5"] = "Observed timestamp rows"

    def shares(row_number, records):
        # Use the same timestamps for all three group contributions.
        common = [
            row for row in records
            if all(row[group] is not None for group in GROUPS)
        ]
        means = {
            group: average([row[group] for row in common])
            for group in GROUPS
        }
        total = (
            fsum(means.values())
            if all(value is not None for value in means.values())
            else None
        )

        if total is not None and total > 0:
            mon.cell(
                row_number, 18,
                (means["Ross"] + 0.5 * means["Chillers"]) / total,
            )
            mon.cell(
                row_number, 19,
                (means["SEH"] + 0.5 * means["Chillers"]) / total,
            )

        for column in [18, 19]:
            mon.cell(row_number, column).number_format = "0.0%"

        return means

    for month_number in range(1, 13):
        month = f"{year}-{month_number:02d}"
        row_number = month_number + 5

        write("kW-Monthly", row_number, [
            datetime(year, month_number, 1),
            calendar.monthrange(year, month_number)[1],
            len(by_month[month]) if month in months_present else None,
            *[monthly[month][column] for column in COLUMNS],
        ])
        mon.cell(row_number, 1).number_format = "mmmm"
        shares(row_number, by_month[month])

        if month in months_present:
            notes = "; ".join(
                f"{group}: {group_lookup[(month, group)]['status']}"
                for group in GROUPS
            )
            mon.cell(row_number, 21, notes)

    write("kW-Monthly", 19, [
        "Observed-period average", None, len(period_records),
        *[annual[column] for column in COLUMNS],
    ])
    common_means = shares(19, period_records)
    mon["U5"] = "Coverage notes"
    mon.column_dimensions["U"].width = 85

    # Daily and monthly summary tables.
    headers = [
        "Date / Month", "Ross average kW (available)",
        "SEH average kW (available)", "Chillers average kW (available)",
        "Combined average kW (available)",
    ]

    for name in ["kW-DailyPivot", "kW-MonthlyPivot"]:
        write(name, 3, headers)
        book[name]["A1"] = f"Available-feeder average Demand - {year}"
        for column in "BCDE":
            book[name].column_dimensions[column].width = 28

    last_month = int(months_present[-1][-2:])
    stop = (
        datetime(year + 1, 1, 1)
        if last_month == 12
        else datetime(year, last_month + 1, 1)
    )

    current = datetime(year, 1, 1)
    row_number = 4

    while current < stop:
        records = by_day[current.date()]
        write("kW-DailyPivot", row_number, [
            current,
            *[
                average([record[column] for record in records])
                for column in ["Ross", "SEH", "Chillers", "Combined"]
            ],
        ])
        day.cell(row_number, 1).number_format = "mm/dd/yyyy"
        row_number += 1
        current += timedelta(days=1)

    for month_number in range(1, 13):
        month = f"{year}-{month_number:02d}"
        write("kW-MonthlyPivot", month_number + 3, [
            calendar.month_abbr[month_number],
            *[
                monthly[month][column]
                for column in ["Ross", "SEH", "Chillers", "Combined"]
            ],
        ])

    # Monthly line chart includes the available Combined total.
    line = LineChart()
    line.title = f"Monthly average available-feeder Demand - {year}"
    line.y_axis.title = "Average Demand (kW)"
    line.y_axis.numFmt = "#,##0"
    line.add_data(
        Reference(pivot, min_col=2, max_col=5, min_row=3, max_row=15),
        titles_from_data=True,
    )
    line.set_categories(
        Reference(pivot, min_col=1, min_row=4, max_row=15)
    )
    line.display_blanks = "gap"
    line.legend.position = "b"
    line.width, line.height = 28, 15

    for series in line.series:
        series.smooth = False

    pivot.add_chart(line, "G3")

    # Stacked columns show the three group averages.
    stacked = BarChart()
    stacked.type = "col"
    stacked.grouping = "stacked"
    stacked.overlap = 100
    stacked.title = f"Ross, SEH and Chillers average Demand - {year}"
    stacked.y_axis.title = "Average available-feeder Demand (kW)"
    stacked.add_data(
        Reference(pivot, min_col=2, max_col=4, min_row=3, max_row=15),
        titles_from_data=True,
    )
    stacked.set_categories(
        Reference(pivot, min_col=1, min_row=4, max_row=15)
    )
    stacked.display_blanks = "gap"
    stacked.legend.position = "b"
    stacked.width, stacked.height = 28, 15
    mon.add_chart(stacked, "A49")

    # Pie uses common observation times, not sums of monthly averages.
    mon["W5"] = "Available group"
    mon["X5"] = "Common-interval average kW"

    for row_number, group in enumerate(GROUPS, 6):
        mon.cell(row_number, 23, group)
        mon.cell(row_number, 24, common_means[group])

    values = list(common_means.values())

    if (
        all(value is not None and value >= 0 for value in values)
        and fsum(values) > 0
    ):
        pie = PieChart()
        pie.title = f"Observed available-feeder Demand shares - {year}"
        pie.add_data(
            Reference(mon, min_col=24, min_row=5, max_row=8),
            titles_from_data=True,
        )
        pie.set_categories(
            Reference(mon, min_col=23, min_row=6, max_row=8)
        )
        pie.dataLabels = DataLabelList()
        pie.dataLabels.showPercent = True
        pie.width, pie.height = 22, 12
        mon.add_chart(pie, "A23")
    else:
        mon["A23"] = "Pie unavailable: missing, negative or all-zero values."

    mon["A21"] = (
        "Shares use common observation times but can exclude missing feeders. "
        "The 50% chiller allocation is a reporting assumption."
    )
    mon["A47"] = (
        "Stacked columns use displayed group averages; "
        "groups can have different observation coverage."
    )

    # Coverage is saved with the workbook.
    cov = book.create_sheet("Coverage")
    cov.append([
        "Month", "Feeder", "Expected timestamps", "Found timestamps",
        "Missing timestamps", "Numeric Demand", "Blank Demand",
    ])

    for (month, feeder), row in sorted(coverage_lookup.items()):
        cov.append([
            month, feeder,
            int(row["expected_timestamp_rows"]),
            int(row["actual_timestamp_rows"]),
            int(row["missing_timestamp_rows"]),
            int(row["numeric_demand"]),
            int(row["blank_demand"]),
        ])

    for column in "ABCDEFG":
        cov.column_dimensions[column].width = 23

    folder = run_folder / "reports"
    folder.mkdir(exist_ok=True)
    output = folder / f"GW Ross & SEH Loads_{year}.xlsx"

    if output.exists():
        book.close()
        raise FileExistsError(
            f"Report already exists:\n{output}\n"
            "Move the existing report before rerunning."
        )

    temporary = folder / (output.stem + ".checking.xlsx")

    try:
        format_report_charts(
            book,
            is_ross=True,
            run_folder=run_folder,
        )
        book.save(temporary)
    finally:
        book.close()

    checked = load_workbook(temporary, data_only=True)

    try:
        # Verify every monthly feeder/group value.
        for month_number in range(1, 13):
            month = f"{year}-{month_number:02d}"

            for column_number, label in enumerate(COLUMNS, 4):
                expected = monthly[month][label]
                actual = checked["kW-Monthly"].cell(
                    month_number + 5, column_number
                ).value

                valid = (
                    actual is None
                    if expected is None
                    else actual is not None
                    and isclose(actual, expected, rel_tol=1e-12, abs_tol=1e-6)
                )

                if not valid:
                    raise ValueError(
                        f"Saved value differs: {month}, {label}"
                    )

        if len(checked["kW-MonthlyPivot"]._charts) != 1:
            raise ValueError("Monthly line chart was not saved.")

        print("All January–December feeder/group values verified.")
        print(
            "Monthly-sheet charts:",
            len(checked["kW-Monthly"]._charts),
        )
        print("Coverage rows:", checked["Coverage"].max_row - 1)

    finally:
        checked.close()

    temporary.replace(output)

    print(f"\nCreated:\n{output}")
    print("Template, CSVs and existing source reports were unchanged.")

    return output


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="Create the Ross/SEH average-Demand workbook."
    )
    parser.add_argument("--run", required=True)
    parser.add_argument("--template", required=True)
    args = parser.parse_args()

    build_ross_report(args.run, args.template)