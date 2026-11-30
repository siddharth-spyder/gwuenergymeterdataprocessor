from pathlib import Path
from copy import copy
from collections import defaultdict
from datetime import datetime, timedelta
from math import fsum, isclose
import calendar
import csv
import json
from chart_formatting import format_report_charts
from openpyxl import load_workbook
from openpyxl.chart import (
    PieChart3D,
    BarChart,
    AreaChart,
    Reference,
)
from openpyxl.chart.label import DataLabelList
from openpyxl.worksheet.views import Selection

SHEETS = [
    "kW", "kW-Monthly", "kW-DailyPivot",
    "kW-MonthlyPivot", "kWh", "kWh-Monthly", "Legend",
]

METERS = ["IC1", "IC2", "IC3", "COGEN", "GEN_STEAM"]


def read_csv(folder, year, name):
    path = folder / f"winpm_{year}_{name}.csv"

    with path.open(newline="", encoding="utf-8-sig") as handle:
        return list(csv.DictReader(handle))


def numeric(value):
    return None if value in ("", None) else float(value)


def complete_sum(values):
    return (
        fsum(values)
        if all(value is not None for value in values)
        else None
    )


def average(values):
    values = [value for value in values if value is not None]
    return fsum(values) / len(values) if values else None


def ratio(part, total):
    return part / total if part is not None and total not in (None, 0) else None


def build_cogen_report(run_folder, template_path):
    run_folder = Path(run_folder).resolve()
    template_path = Path(template_path).resolve()

    status = json.loads(
        (run_folder / "run_status.json").read_text(encoding="utf-8")
    )

    if status["status"] != "CSV_EXPORT_VERIFIED":
        raise ValueError("Select a run with verified CSV exports.")

    year = int(status["year"])

    readings = read_csv(run_folder, year, "readings")
    meter_demand = read_csv(run_folder, year, "demand_meter_monthly")
    group_demand = read_csv(run_folder, year, "demand_group_monthly")
    monthly_energy = read_csv(run_folder, year, "energy_monthly")
    coverage = read_csv(run_folder, year, "coverage")

    demand_lookup = {
        (row["month"], row["meter_tag"].rsplit(".", 1)[-1]):
            numeric(row["average_kw"])
        for row in meter_demand
        if row["report_type"] == "IC / Cogen"
    }

    group_lookup = {
        (row["month"], row["group"]): row
        for row in group_demand
        if row["group"] in {"PEPCO", "Cogen"}
    }

    energy_lookup = {
        (row["month"], row["meter_tag"].rsplit(".", 1)[-1]): row
        for row in monthly_energy
        if row["report_type"] == "IC / Cogen"
    }

    months = sorted({
        row["month"]
        for row in monthly_energy
        if row["report_type"] == "IC / Cogen"
    })

    if not months:
        raise ValueError("No IC/Cogen monthly results found.")

    # Align measurements at the same timestamp occurrence.
    intervals = {}

    for row in readings:
        if row["report_type"] != "IC / Cogen":
            continue

        timestamp = datetime.fromisoformat(row["timestamp"])
        occurrence = int(row["timestamp_occurrence"])
        meter = row["meter_tag"].rsplit(".", 1)[-1]

        if meter not in METERS:
            raise ValueError(f"Unknown IC/Cogen meter: {meter}")

        item = intervals.setdefault(
            (timestamp, occurrence),
            {"demand": {}, "energy": {}},
        )

        if meter in item["demand"]:
            raise ValueError(f"Duplicate interval/meter: {timestamp}, {meter}")

        item["demand"][meter] = numeric(row.get("demand_kw"))
        item["energy"][meter] = numeric(row.get("energy_net_kwh"))

    # Build complete timestamp-level group totals.
    by_day = defaultdict(list)
    by_month = defaultdict(list)

    for (timestamp, occurrence), item in sorted(intervals.items()):
        p = complete_sum([
            item["demand"].get(meter)
            for meter in ["IC1", "IC2", "IC3"]
        ])
        c = complete_sum([
            item["demand"].get(meter)
            for meter in ["COGEN", "GEN_STEAM"]
        ])

        item["pepco"] = p
        item["cogen"] = c
        item["combined"] = complete_sum([p, c])

        if timestamp <= datetime(year, 1, 1):
            continue

        ending_period = timestamp - timedelta(microseconds=1)

        if ending_period.year != year:
            continue

        by_day[ending_period.date()].append(item)
        by_month[ending_period.strftime("%Y-%m")].append(item)

    book = load_workbook(template_path)

    try:
        if book.sheetnames != SHEETS:
            raise ValueError(
                f"Unexpected template sheets: {book.sheetnames}"
            )

        # Retain styles, but remove all old cell values and charts.
        styles = {}

        for name in SHEETS:
            sheet = book[name]
            sample = 6 if name in {
                "kW", "kWh", "kW-Monthly", "kWh-Monthly"
            } else 4

            styles[name] = {
                column: copy(sheet.cell(sample, column)._style)
                for column in range(1, 18)
            }

            for merged in list(sheet.merged_cells.ranges):
                sheet.unmerge_cells(str(merged))

            for row in sheet:
                for cell in row:
                    cell.value = None
                    cell.comment = None

            sheet._charts.clear()
            sheet.auto_filter.ref = None
            sheet.freeze_panes = None
            sheet.sheet_view.pane = None
            sheet.sheet_view.selection = [
                Selection(activeCell="A1", sqref="A1")
            ]
            sheet.print_area = None

        def write(name, row_number, values):
            sheet = book[name]

            for column, value in enumerate(values, 1):
                cell = sheet.cell(row_number, column)
                cell.value = value

                if column in styles[name]:
                    cell._style = copy(styles[name][column])

                cell.number_format = (
                    "#,##0.000"
                    if isinstance(value, (int, float))
                    else "General"
                )

        detail_headers = [
            "Month", "Date", "Recorded time",
            "IC1", "IC2", "IC3", "Pepco Total",
            "CTG", "STG", "Cogen Total", "Combined Total",
        ]

        for name in ["kW", "kWh"]:
            sheet = book[name]
            sheet["A1"] = (
                f"GW Cogen - {year} - "
                + ("Recorded Demand (kW)" if name == "kW"
                   else "Original net Energy counters (kWh)")
            )
            sheet["A2"] = (
                "Original readings; blanks remain missing. "
                "Monthly Energy corrections are reported separately."
            )

            write(name, 5, detail_headers + ["Timestamp occurrence"])
            sheet.freeze_panes = "A6"

        # Include the opening baseline in detail sheets.
        for row_number, ((timestamp, occurrence), item) in enumerate(
            sorted(intervals.items()), 6
        ):
            prefix = [
                (timestamp - timedelta(microseconds=1))
                    .replace(day=1, hour=0, minute=0, second=0, microsecond=0),
                timestamp.replace(hour=0, minute=0, second=0, microsecond=0),
                timestamp.time(),
            ]

            for name, field in [("kW", "demand"), ("kWh", "energy")]:
                values = [item[field].get(meter) for meter in METERS]
                p = complete_sum(values[:3])
                c = complete_sum(values[3:])

                write(name, row_number, prefix + [
                    *values[:3], p,
                    *values[3:], c,
                    complete_sum([p, c]),
                    occurrence,
                ])

                sheet = book[name]
                sheet.cell(row_number, 1).number_format = "mmm-yyyy"
                sheet.cell(row_number, 2).number_format = "mm/dd/yyyy"
                sheet.cell(row_number, 3).number_format = "hh:mm"
                sheet.cell(row_number, 12).number_format = "0"

        monthly_headers = [
            "Month", "No. Days", "Expected 15-Min Intervals",
            "IC1", "IC2", "IC3", "Pepco Total",
            "CTG", "STG", "Cogen Total", "Combined Total",
            None, "Pepco share", "Cogen share",
            "Demand coverage", "Energy status", "Review notes",
        ]

        for name in ["kW-Monthly", "kWh-Monthly"]:
            book[name]["A1"] = (
                f"GW Cogen - {year} - "
                + ("Monthly average Demand (kW)"
                   if name == "kW-Monthly"
                   else "Monthly Energy (kWh)")
            )
            write(name, 5, monthly_headers)
            book[name].freeze_panes = "A6"
            book[name].column_dimensions["O"].width = 45
            book[name].column_dimensions["P"].width = 35
            book[name].column_dimensions["Q"].width = 65

        monthly_checks = []
        common_all = []

        for row_number, month in enumerate(months, 6):
            month_date = datetime.strptime(month, "%Y-%m")
            p_row = group_lookup[(month, "PEPCO")]
            c_row = group_lookup[(month, "Cogen")]

            p = numeric(p_row["complete_average_kw"])
            c = numeric(c_row["complete_average_kw"])

            common = [
                item for item in by_month[month]
                if item["combined"] is not None
            ]
            common_all.extend(common)

            combined = average([item["combined"] for item in common])
            common_p = average([item["pepco"] for item in common])
            common_c = average([item["cogen"] for item in common])

            coverage_text = (
                f"PEPCO: {p_row['status']}; Cogen: {c_row['status']}"
            )

            energy_rows = [
                energy_lookup[(month, meter)] for meter in METERS
            ]
            energy_values = [
                numeric(item["usage_kwh"]) for item in energy_rows
            ]
            energy_status = "; ".join(sorted({
                item["reconciliation_status"] for item in energy_rows
            }))

            notes = (
                "Demand averages use available complete-group intervals. "
                "Demand shares use common five-meter intervals."
            )

            if "INCOMPLETE_TIME_COVERAGE" in coverage_text:
                notes += " Demand does not cover the whole month."

            if "INCOMPLETE_DAILY_TOTAL" in energy_status:
                notes += (
                    " Monthly Energy has boundary readings, "
                    "but daily Energy results are incomplete."
                )

            prefix = [
                month_date,
                calendar.monthrange(year, month_date.month)[1],
                int(p_row["expected_intervals"]),
            ]

            demand_values = [
                demand_lookup[(month, meter)] for meter in METERS
            ]

            write("kW-Monthly", row_number, prefix + [
                *demand_values[:3], p,
                *demand_values[3:], c, combined, None,
                ratio(common_p, combined),
                ratio(common_c, combined),
                coverage_text, energy_status, notes,
            ])

            ep = complete_sum(energy_values[:3])
            ec = complete_sum(energy_values[3:])
            et = complete_sum([ep, ec])

            write("kWh-Monthly", row_number, prefix + [
                *energy_values[:3], ep,
                *energy_values[3:], ec, et, None,
                ratio(ep, et), ratio(ec, et),
                coverage_text, energy_status, notes,
            ])

            for name in ["kW-Monthly", "kWh-Monthly"]:
                book[name].cell(row_number, 1).number_format = "mmmm"
                for column in [13, 14]:
                    book[name].cell(row_number, column).number_format = "0.0%"

            monthly_checks.append(
                (row_number, p, c, ep, ec)
            )

        # Daily Demand summary, including dates with no available readings.
        write("kW-DailyPivot", 3, [
            "Date", "PEPCO average kW", "Cogen average kW",
            "Combined average kW", "Combined peak kW",
            "Complete five-meter intervals",
        ])

        day = datetime(year, 1, 1).date()
        last_month = datetime.strptime(months[-1], "%Y-%m")
        stop = (
            datetime(year + 1, 1, 1)
            if last_month.month == 12
            else datetime(year, last_month.month + 1, 1)
        ).date()

        row_number = 4

        while day < stop:
            items = by_day[day]
            combined_values = [
                item["combined"] for item in items
                if item["combined"] is not None
            ]

            write("kW-DailyPivot", row_number, [
                datetime.combine(day, datetime.min.time()),
                average([item["pepco"] for item in items]),
                average([item["cogen"] for item in items]),
                average(combined_values),
                max(combined_values) if combined_values else None,
                len(combined_values),
            ])

            book["kW-DailyPivot"].cell(
                row_number, 1
            ).number_format = "mm/dd/yyyy"

            day += timedelta(days=1)
            row_number += 1

        write("kW-MonthlyPivot", 3, [
            "Month", "PEPCO average kW",
            "Cogen average kW", "Combined average kW",
        ])

        for index, month in enumerate(months, 4):
            source_row = index + 2
            write("kW-MonthlyPivot", index, [
                datetime.strptime(month, "%Y-%m").strftime("%b"),
                book["kW-Monthly"].cell(source_row, 7).value,
                book["kW-Monthly"].cell(source_row, 10).value,
                book["kW-Monthly"].cell(source_row, 11).value,
            ])

        # Common-interval helpers support honest Demand-share pies.
        monthly_sheet = book["kW-Monthly"]
        helper_row = max(22, len(months) + 9)

        write("kW-Monthly", helper_row, [
            "Common-interval Demand shares"
        ])
        monthly_sheet.cell(helper_row, 25, "Period")
        monthly_sheet.cell(helper_row, 26, "PEPCO")
        monthly_sheet.cell(helper_row, 27, "Cogen")

        pie_data = [(
            "Overall observed period",
            average([item["pepco"] for item in common_all]),
            average([item["cogen"] for item in common_all]),
        )]

        for month in months:
            common = [
                item for item in by_month[month]
                if item["combined"] is not None
            ]
            pie_data.append((
                datetime.strptime(month, "%Y-%m").strftime("%B"),
                average([item["pepco"] for item in common]),
                average([item["cogen"] for item in common]),
            ))

        chart_start = helper_row + len(pie_data) + 3

        for index, (label, p, c) in enumerate(pie_data):
            helper = helper_row + index + 1
            monthly_sheet.cell(helper, 25, label)
            monthly_sheet.cell(helper, 26, p)
            monthly_sheet.cell(helper, 27, c)

            if p is None or c is None or min(p, c) < 0 or p + c <= 0:
                continue

            pie = PieChart3D()
            pie.title = f"{label} - observed Demand share"
            pie.add_data(
                Reference(
                    monthly_sheet,
                    min_col=26, max_col=27,
                    min_row=helper, max_row=helper,
                ),
                from_rows=True,
            )
            pie.set_categories(
                Reference(
                    monthly_sheet,
                    min_col=26, max_col=27,
                    min_row=helper_row, max_row=helper_row,
                )
            )
            pie.dataLabels = DataLabelList()
            pie.dataLabels.showPercent = True
            pie.width, pie.height = 12, 9

            anchor_column = ["A", "I", "Q"][index % 3]
            anchor_row = chart_start + (index // 3) * 19
            monthly_sheet.add_chart(
                pie, f"{anchor_column}{anchor_row}"
            )

        # Monthly comparison charts: PEPCO and Cogen only.
        pivot = book["kW-MonthlyPivot"]
        chart_bottom = chart_start + ((len(pie_data) + 2) // 3) * 19 + 2

        for chart_class, anchor in [
            (BarChart, f"A{chart_bottom}"),
            (AreaChart, f"Q{chart_bottom}"),
        ]:
            chart = chart_class()
            chart.title = f"Monthly observed average Demand - {year}"
            chart.y_axis.title = "Average Demand (kW)"
            chart.x_axis.title = "Month"
            chart.grouping = "stacked"

            if isinstance(chart, BarChart):
                chart.type = "col"
                chart.overlap = 100

            chart.add_data(
                Reference(
                    pivot, min_col=2, max_col=3,
                    min_row=3, max_row=3 + len(months),
                ),
                titles_from_data=True,
            )
            chart.set_categories(
                Reference(
                    pivot, min_col=1,
                    min_row=4, max_row=3 + len(months),
                )
            )
            chart.display_blanks = "gap"
            chart.legend.position = "b"
            chart.width, chart.height = 24, 12
            monthly_sheet.add_chart(chart, anchor)

        pivot_chart = BarChart()
        pivot_chart.type = "col"
        pivot_chart.grouping = "stacked"
        pivot_chart.overlap = 100
        pivot_chart.title = f"Monthly observed average Demand - {year}"
        pivot_chart.y_axis.title = "Average Demand (kW)"
        pivot_chart.add_data(
            Reference(
                pivot, min_col=2, max_col=3,
                min_row=3, max_row=3 + len(months),
            ),
            titles_from_data=True,
        )
        pivot_chart.set_categories(
            Reference(
                pivot, min_col=1,
                min_row=4, max_row=3 + len(months),
            )
        )
        pivot_chart.width, pivot_chart.height = 25, 13
        pivot.add_chart(pivot_chart, f"A{len(months) + 7}")

        legend_rows = [
            ["Item", "Explanation"],
            ["Reporting year", str(year)],
            ["CSV source", str(run_folder)],
            ["Demand", "Average of available recorded kW readings."],
            ["Complete group", "All required meters present at the same timestamp occurrence."],
            ["Combined Demand", "Average over common five-meter intervals."],
            ["Demand pie shares", "Calculated on common five-meter intervals."],
            ["Energy detail", "Original net counters; no rollover offsets added to detail values."],
            ["Monthly Energy", "Opening/closing net-counter difference plus supported corrections."],
            ["CTG", "Reporting label for COGEN."],
            ["STG", "Reporting label for GEN_STEAM."],
            ["Missing readings", "Remain blank; no copied or invented readings."],
            ["Opening baseline", "January 1 midnight closes the previous year's interval."],
            ["Arithmetic MATCH", "Daily/monthly consistency, not independent source validation."],
        ]

        for index, values in enumerate(legend_rows, 1):
            write("Legend", index, values)

        book["Legend"].column_dimensions["A"].width = 28
        book["Legend"].column_dimensions["B"].width = 110

        for name in ["kW", "kWh"]:
            book[name].auto_filter.ref = (
                f"A5:L{len(intervals) + 5}"
            )

        for name in ["kW-DailyPivot", "kW-MonthlyPivot"]:
            book[name].freeze_panes = "A4"

        # Use a new report folder; never overwrite the template.
        report_folder = run_folder / "reports"
        report_folder.mkdir(exist_ok=True)

        filename = (
            f"GW_Cogen_Demand_and_Production_{year}_"
            f"{datetime.strptime(months[0], '%Y-%m'):%b}_"
            f"{datetime.strptime(months[-1], '%Y-%m'):%b}.xlsx"
        )
        output = report_folder / filename

        if output.exists():
            raise FileExistsError(
                f"Report already exists:\n{output}\n"
                "Move the existing report before rerunning."
            )

        temporary = report_folder / (output.stem + ".checking.xlsx")
        format_report_charts(
            book,
            is_ross=False,
            run_folder=run_folder,
        )       
        book.save(temporary)

    finally:
        book.close()

    # Verify monthly values and chart counts after saving.
    checked = load_workbook(temporary, data_only=True)

    try:
        if checked.sheetnames != SHEETS:
            raise ValueError("Saved sheet structure differs.")

        for row, p, c, ep, ec in monthly_checks:
            for name, column, expected in [
                ("kW-Monthly", 7, p),
                ("kW-Monthly", 10, c),
                ("kWh-Monthly", 7, ep),
                ("kWh-Monthly", 10, ec),
            ]:
                actual = checked[name].cell(row, column).value

                if expected is None:
                    valid = actual is None
                else:
                    valid = (
                        actual is not None
                        and isclose(actual, expected, rel_tol=1e-12, abs_tol=1e-6)
                    )

                if not valid:
                    raise ValueError(
                        f"Saved monthly value differs: "
                        f"{name}, row {row}, column {column}"
                    )

        print("Monthly PEPCO/Cogen Demand and Energy values verified.")
        print(
            "Monthly charts:",
            len(checked["kW-Monthly"]._charts),
        )
        print(
            "Monthly-summary charts:",
            len(checked["kW-MonthlyPivot"]._charts),
        )

    finally:
        checked.close()

    temporary.replace(output)

    print(f"\nCreated:\n{output}")
    print("Template, source CSVs and original reports were unchanged.")

    return output


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="Create the Cogen/PEPCO Excel report."
    )
    parser.add_argument("--run", required=True)
    parser.add_argument("--template", required=True)
    args = parser.parse_args()

    build_cogen_report(args.run, args.template)