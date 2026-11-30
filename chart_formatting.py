from pathlib import Path
from datetime import datetime, date
from math import fsum
import calendar
import csv
import json
import shutil
from math import isclose
from openpyxl import load_workbook
from openpyxl.chart import BarChart, AreaChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import SeriesLabel, DataPoint
from openpyxl.chart.data_source import (
    AxDataSource,
    StrRef,
    StrData,
    StrVal,
)
from openpyxl.drawing.spreadsheet_drawing import AbsoluteAnchor
from openpyxl.drawing.xdr import XDRPoint2D, XDRPositiveSize2D
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils.units import cm_to_EMU
from openpyxl.utils.cell import range_to_tuple
from openpyxl.chart.layout import Layout, ManualLayout

COGEN_COLORS = ["245A81", "92D050", "8064A2"]
ROSS_COLORS = ["245A81", "D99A32", "569C79", "8064A2"]

ROSS_GROUPS = {
    "Ross": ["F02", "F06", "F07", "F09", "F10"],
    "SEH": ["F01", "F11"],
    "Chillers": ["F05", "F08"],
}

ROSS_COLUMNS = [
    "F02", "F06", "F07", "F09", "F10", "Ross",
    "F01", "F11", "SEH",
    "F05", "F08", "Chillers", "Combined",
]


# ------------------------------------------------------------
# General helpers
# ------------------------------------------------------------
def worksheet_values(book):
    """Capture nonempty worksheet values for verification."""
    return {
        (sheet.title, cell.coordinate): cell.value
        for sheet in book.worksheets
        for row in sheet
        for cell in row
        if cell.value is not None
    }


def numeric(value):
    return None if value in ("", None) else float(value)


def available_sum(values):
    values = [value for value in values if value is not None]
    return fsum(values) if values else None


def chart_title_text(chart):
    if chart.title is None:
        return ""

    return " ".join(
        element.text
        for element in chart.title.to_tree().iter()
        if element.tag.rsplit("}", 1)[-1] == "t"
        and element.text
    ).replace("\u2014", "-").replace("\u2013", "-")


def reset_chart_layout(chart):
    chart.layout = None
    chart.plot_area.layout = None

    if chart.title is not None:
        chart.title.layout = None
        chart.title.overlay = False

    if chart.legend is not None:
        chart.legend.layout = None
        chart.legend.overlay = False


def place_chart(chart, x, y, width, height):
    """Use worksheet-independent absolute chart positions."""
    chart.width = width
    chart.height = height

    chart.anchor = AbsoluteAnchor(
        pos=XDRPoint2D(
            x=cm_to_EMU(x),
            y=cm_to_EMU(y),
        ),
        ext=XDRPositiveSize2D(
            cx=cm_to_EMU(width),
            cy=cm_to_EMU(height),
        ),
    )


def row_top_cm(sheet, row_number):
    default_height = sheet.sheet_format.defaultRowHeight or 15

    points = sum(
        sheet.row_dimensions[row].height or default_height
        for row in range(1, row_number)
    )

    return points * 2.54 / 72


def content_bottom_row(sheet):
    return max(
        (
            cell.row
            for row in sheet
            for cell in row
            if cell.value is not None
        ),
        default=1,
    )


def category_reference(series):
    if series.cat is None:
        return None

    for name in ("strRef", "numRef"):
        reference = getattr(series.cat, name, None)

        if reference is not None and reference.f:
            return reference.f

    return None


def fix_month_categories(book, chart):
    """Supply explicit string categories and cached month labels."""
    for series in chart.series:
        formula = category_reference(series)

        if not formula:
            continue

        sheet_name, bounds = range_to_tuple(formula)
        min_col, min_row, max_col, max_row = bounds
        sheet = book[sheet_name]

        labels = []

        for row in sheet.iter_rows(
            min_row=min_row,
            max_row=max_row,
            min_col=min_col,
            max_col=max_col,
            values_only=True,
        ):
            for value in row:
                if isinstance(value, (datetime, date)):
                    label = value.strftime("%b")
                else:
                    label = "" if value is None else str(value)

                labels.append(label)

        series.cat = AxDataSource(
            strRef=StrRef(
                f=formula,
                strCache=StrData(
                    ptCount=len(labels),
                    pt=[
                        StrVal(idx=index, v=label)
                        for index, label in enumerate(labels)
                    ],
                ),
            )
        )


# ------------------------------------------------------------
# Demand chart formatting
# ------------------------------------------------------------
def format_axis_chart(book, chart, is_ross):
    fix_month_categories(book, chart)
    reset_chart_layout(chart)

    chart.roundedCorners = False
    chart.title = (
        "Monthly average Demand (kW) - available feeders"
        if is_ross
        else "Monthly average Demand (kW)"
    )
    chart.title.overlay = False

    # Units stay in the chart title to avoid tick-label overlap.
    chart.x_axis.title = None
    chart.x_axis.delete = False
    chart.x_axis.axPos = "b"
    chart.x_axis.tickLblPos = "low"
    chart.x_axis.tickLblSkip = 1
    chart.x_axis.tickMarkSkip = 1
    chart.x_axis.scaling.orientation = "minMax"

    chart.y_axis.title = "Average Demand (kW)"
    chart.y_axis.title.overlay = False

    # Position the title separately from the numeric tick labels.
    chart.y_axis.title.layout = Layout(
        manualLayout=ManualLayout(
            xMode="edge",
            yMode="edge",
            x=0.01,
            y=0.35,
        )
    )
    chart.y_axis.delete = False
    chart.y_axis.axPos = "l"
    chart.y_axis.tickLblPos = "nextTo"
    chart.y_axis.numFmt = "#,##0"
    chart.y_axis.scaling.orientation = "minMax"

    if chart.legend is not None:
        chart.legend.position = "b"
        chart.legend.overlay = False
        chart.legend.layout = None

    chart.display_blanks = "gap"
    chart.dataLabels = None

    labels = (
        ["Ross", "SEH", "Chillers", "Combined"]
        if is_ross
        else ["PEPCO", "Cogen", "Combined"]
    )
    colors = ROSS_COLORS if is_ross else COGEN_COLORS

    for index, series in enumerate(chart.series):
        label = (
            labels[index]
            if index < len(labels)
            else f"Series {index + 1}"
        )
        color = colors[index % len(colors)]

        series.tx = SeriesLabel(v=label)

        if isinstance(chart, LineChart):
            series.smooth = False
            series.marker.symbol = "none"
            series.graphicalProperties.line.solidFill = color
            series.graphicalProperties.line.width = 25400
        else:
            series.graphicalProperties.solidFill = color
            series.graphicalProperties.line.noFill = True

    if isinstance(chart, BarChart):
        chart.gapWidth = 65


def format_pie(chart, is_ross):
    title = chart_title_text(chart)

    reset_chart_layout(chart)
    chart.roundedCorners = False

    title = title.replace(
        "Overall observed period - observed Demand share",
        "Overall Demand share",
    ).replace(
        "Observed available-feeder Demand shares",
        "Available-feeder Demand shares",
    ).replace(
        " - observed Demand share",
        " - Demand share",
    )

    if title:
        chart.title = title
        chart.title.overlay = False

    labels = DataLabelList()
    labels.showLegendKey = False
    labels.showVal = False
    labels.showCatName = False
    labels.showSerName = False
    labels.showPercent = True
    labels.showLeaderLines = False
    labels.dLblPos = "ctr"
    labels.numFmt = "0%"

    chart.dataLabels = labels
    colors = ROSS_COLORS[:3] if is_ross else COGEN_COLORS[:2]

    for series in chart.series:
        if hasattr(series, "dLbls"):
            series.dLbls = None

        points = []

        for index, color in enumerate(colors):
            point = DataPoint(idx=index)
            point.graphicalProperties.solidFill = color
            point.graphicalProperties.line.noFill = True
            points.append(point)

        series.data_points = points

    if chart.legend is not None:
        chart.legend.position = "b"
        chart.legend.overlay = False
        chart.legend.layout = None


# ------------------------------------------------------------
# Ross/SEH monthly Energy sheet
# ------------------------------------------------------------
def create_ross_energy_sheet(book, run_folder, year):
    if "kWh-Monthly" in book.sheetnames:
        return book["kWh-Monthly"]

    path = Path(run_folder) / f"winpm_{year}_energy_monthly.csv"

    with path.open(newline="", encoding="utf-8-sig") as handle:
        rows = [
            row for row in csv.DictReader(handle)
            if row["report_type"] != "IC / Cogen"
        ]

    lookup = {}

    for row in rows:
        feeder = row["meter_tag"].rsplit(".", 1)[-1]
        key = (row["month"], feeder)

        if key in lookup:
            raise ValueError(f"Duplicate monthly Energy result: {key}")

        lookup[key] = row

    months = {row["month"] for row in rows}

    if not months:
        raise ValueError("No Ross/SEH monthly Energy results found.")

    sheet = book.create_sheet("kWh-Monthly")

    sheet["A1"] = f"Ross and SEH Monthly Energy (kWh) - {year}"
    sheet["A2"] = (
        "Calculated Energy-counter changes. Available-feeder group "
        "subtotals exclude missing Energy; missing is not zero."
    )
    sheet["A3"] = (
        "Partial group subtotals are not complete building consumption. "
        "See the notes beside each month."
    )

    headers = [
        "Month", None, None,
        "F2", "F6", "F7", "F9", "F10",
        "Ross Energy (available)",
        "F1", "F11", "SEH Energy (available)",
        "F5", "F8", "Chillers Energy (available)",
        "Combined Energy (available)",
        "Energy notes",
    ]

    for column, heading in enumerate(headers, 1):
        cell = sheet.cell(5, column, heading)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="245A81")
        cell.alignment = Alignment(wrap_text=True)

    sheet.row_dimensions[5].height = 45
    sheet.column_dimensions["A"].width = 18
    sheet.column_dimensions["Q"].width = 85

    for column in range(4, 17):
        sheet.column_dimensions[
            sheet.cell(5, column).column_letter
        ].width = 23

    feeders = [
        feeder
        for members in ROSS_GROUPS.values()
        for feeder in members
    ]

    for month_number in range(1, 13):
        month = f"{year}-{month_number:02d}"
        row_number = month_number + 5

        sheet.cell(row_number, 1, datetime(year, month_number, 1))
        sheet.cell(row_number, 1).number_format = "mmmm"

        if month not in months:
            continue

        values = {}
        notes = []

        for feeder in feeders:
            source = lookup.get((month, feeder))
            values[feeder] = (
                numeric(source["usage_kwh"])
                if source is not None
                else None
            )

        for group, members in ROSS_GROUPS.items():
            values[group] = available_sum([
                values[feeder] for feeder in members
            ])

            unavailable = [
                feeder for feeder in members
                if values[feeder] is None
            ]

            if unavailable:
                notes.append(
                    f"{group}: missing Energy for "
                    + ", ".join(unavailable)
                )

        values["Combined"] = available_sum([
            values[feeder] for feeder in feeders
        ])

        for feeder in feeders:
            source = lookup.get((month, feeder))

            if source and source["reconciliation_status"] not in {
                "MATCH", "NO_ENERGY_DATA"
            }:
                notes.append(
                    f"{feeder}: {source['reconciliation_status']}"
                )

        for column, label in enumerate(ROSS_COLUMNS, 4):
            cell = sheet.cell(row_number, column, values[label])
            cell.number_format = "#,##0.000"

        sheet.cell(
            row_number, 17,
            "; ".join(notes) if notes else "All feeder Energy available",
        )

    return sheet


# ------------------------------------------------------------
# Monthly Energy stacked chart
# ------------------------------------------------------------
def add_energy_chart(book, run_folder, year, is_ross):
    sheet = (
        create_ross_energy_sheet(book, run_folder, year)
        if is_ross
        else book["kWh-Monthly"]
    )

    title = (
        f"Monthly available-feeder Energy (kWh) - {year}"
        if is_ross
        else f"Monthly Energy (kWh) - {year}"
    )

    # Replace only the Energy chart created by this function.
    sheet._charts = [
        chart for chart in sheet._charts
        if chart_title_text(chart) != title
    ]

    if is_ross:
        labels = ["Ross", "SEH", "Chillers"]
        source_columns = [9, 12, 15]
        colors = ROSS_COLORS[:3]
    else:
        labels = ["PEPCO", "Cogen"]
        source_columns = [7, 10]
        colors = COGEN_COLORS[:2]

    helper_column = 29  # AC
    helper_row = 5

    sheet.cell(helper_row, helper_column, "Month")

    for index, label in enumerate(labels, 1):
        sheet.cell(helper_row, helper_column + index, label)

    for month_number in range(1, 13):
        source_row = None

        for row_number in range(6, 18):
            value = sheet.cell(row_number, 1).value

            if (
                isinstance(value, (datetime, date))
                and value.year == year
                and value.month == month_number
            ):
                source_row = row_number
                break

        target_row = helper_row + month_number

        sheet.cell(
            target_row, helper_column,
            calendar.month_abbr[month_number],
        )

        for index, source_column in enumerate(source_columns, 1):
            value = (
                sheet.cell(source_row, source_column).value
                if source_row is not None
                else None
            )

            if value is not None and (
                not isinstance(value, (int, float))
                or isinstance(value, bool)
            ):
                raise ValueError(
                    "Monthly Energy chart requires numeric values: "
                    f"{sheet.title}, month {month_number}"
                )

            sheet.cell(
                target_row, helper_column + index
            ).value = value

    chart = BarChart()
    chart.type = "col"
    chart.grouping = "stacked"
    chart.overlap = 100
    chart.gapWidth = 65
    chart.title = title
    chart.title.overlay = False

    chart.y_axis.title = "Monthly Energy (kWh)"
    chart.y_axis.title.overlay = False
    chart.y_axis.title.layout = Layout(
        manualLayout=ManualLayout(
            xMode="edge",
            yMode="edge",
            x=0.01,
            y=0.35,
        )
    )
    chart.y_axis.numFmt = "#,##0"
    chart.y_axis.delete = False
    chart.y_axis.tickLblPos = "nextTo"

    chart.x_axis.title = None
    chart.x_axis.delete = False
    chart.x_axis.tickLblPos = "low"
    chart.x_axis.tickLblSkip = 1
    chart.x_axis.tickMarkSkip = 1

    chart.legend.position = "b"
    chart.legend.overlay = False
    chart.display_blanks = "gap"

    chart.add_data(
        Reference(
            sheet,
            min_col=helper_column + 1,
            max_col=helper_column + len(labels),
            min_row=helper_row,
            max_row=helper_row + 12,
        ),
        titles_from_data=True,
    )

    chart.set_categories(
        Reference(
            sheet,
            min_col=helper_column,
            min_row=helper_row + 1,
            max_row=helper_row + 12,
        )
    )

    fix_month_categories(book, chart)

    for series, label, color in zip(chart.series, labels, colors):
        series.tx = SeriesLabel(v=label)
        series.graphicalProperties.solidFill = color
        series.graphicalProperties.line.noFill = True

    top = row_top_cm(sheet, content_bottom_row(sheet) + 4)

    for existing in sheet._charts:
        anchor = existing.anchor

        if isinstance(anchor, AbsoluteAnchor):
            bottom = (anchor.pos.y + anchor.ext.cy) / 360000
            top = max(top, bottom + 1)

    place_chart(chart, 1, top, 28, 16)
    sheet.add_chart(chart)


# ------------------------------------------------------------
# Shared formatter: called before either generator saves
# ------------------------------------------------------------
def format_report_charts(book, is_ross=False, run_folder=None):
    rectangles = {}

    def position(sheet, chart, x, y, width, height):
        place_chart(chart, x, y, width, height)
        rectangles.setdefault(sheet.title, []).append(
            (x, y, x + width, y + height)
        )

    for sheet in book.worksheets:
        if sheet.title == "kWh-Monthly":
            continue

        charts = list(sheet._charts)

        if not charts:
            continue

        pies = [
            chart for chart in charts
            if "Pie" in type(chart).__name__
        ]
        axis_charts = [
            chart for chart in charts
            if isinstance(chart, (BarChart, AreaChart, LineChart))
        ]

        for chart in pies:
            format_pie(chart, is_ross)

        for chart in axis_charts:
            format_axis_chart(book, chart, is_ross)

        if is_ross and sheet.title == "kW-Monthly":
            # Pie below the share note in A21.
            pie_top = row_top_cm(sheet, 23)

            for index, chart in enumerate(pies):
                position(
                    sheet, chart,
                    1 + index * 15, pie_top, 14, 10,
                )

            # Stacked chart below the note in A47.
            stacked_top = row_top_cm(sheet, 49)

            for index, chart in enumerate(axis_charts):
                position(
                    sheet, chart,
                    1, stacked_top + index * 17, 28, 16,
                )

            continue

        top = row_top_cm(sheet, content_bottom_row(sheet) + 4)

        if sheet.title == "kW-Monthly":
            for index, chart in enumerate(pies):
                position(
                    sheet, chart,
                    1 + (index % 3) * 15,
                    top + (index // 3) * 11,
                    14, 10,
                )

            pie_rows = (len(pies) + 2) // 3
            comparison_top = top + pie_rows * 11 + 1

            for index, chart in enumerate(axis_charts):
                position(
                    sheet, chart,
                    1 + (index % 2) * 29,
                    comparison_top + (index // 2) * 17,
                    28, 16,
                )

        else:
            for index, chart in enumerate(pies):
                position(
                    sheet, chart,
                    1, top + index * 11, 14, 10,
                )

            axis_top = top + len(pies) * 11

            for index, chart in enumerate(axis_charts):
                position(
                    sheet, chart,
                    1, axis_top + index * 17, 28, 16,
                )

    for sheet_name, boxes in rectangles.items():
        for index, first in enumerate(boxes):
            for second in boxes[index + 1:]:
                if (
                    first[0] < second[2]
                    and second[0] < first[2]
                    and first[1] < second[3]
                    and second[1] < first[3]
                ):
                    raise ValueError(
                        f"Overlapping chart rectangles on {sheet_name}"
                    )

    if run_folder is not None:
        status = json.loads(
            (Path(run_folder) / "run_status.json").read_text(
                encoding="utf-8"
            )
        )

        if status["status"] != "CSV_EXPORT_VERIFIED":
            raise ValueError("Select a verified CSV run.")

        add_energy_chart(
            book,
            run_folder,
            int(status["year"]),
            is_ross,
        )

    return sum(len(sheet._charts) for sheet in book.worksheets)


# ------------------------------------------------------------
# Save verification diagnostics
# ------------------------------------------------------------
def print_cell_differences(expected, actual, limit=20):
    missing = object()
    differences = []
    rounding_count = 0

    for key in sorted(set(expected) | set(actual)):
        before = expected.get(key, missing)
        after = actual.get(key, missing)

        if before is missing or after is missing:
            same = before is after

        elif (
            isinstance(before, (int, float))
            and not isinstance(before, bool)
            and isinstance(after, (int, float))
            and not isinstance(after, bool)
        ):
            same = isclose(
                before,
                after,
                rel_tol=0.0,
                abs_tol=1e-8,
            )

            if same and before != after:
                rounding_count += 1

        else:
            same = before == after

        if not same:
            differences.append((key, before, after))

    if rounding_count:
        print(
            f"\nAccepted {rounding_count} numeric save-rounding "
            "differences within an absolute tolerance of 1e-8."
        )

    if differences:
        print("\nSAVED-CELL DIFFERENCES")

        for key, before, after in differences[:limit]:
            sheet_name, coordinate = key

            before_text = (
                "<absent>"
                if before is missing
                else f"{before!r} ({type(before).__name__})"
            )
            after_text = (
                "<absent>"
                if after is missing
                else f"{after!r} ({type(after).__name__})"
            )

            print(
                f"\n{sheet_name}!{coordinate}\n"
                f"  Before save: {before_text}\n"
                f"  After save:  {after_text}"
            )

        print(f"\nTotal differing cells: {len(differences)}")

    return len(differences)


# ------------------------------------------------------------
# Patch existing workbooks
# ------------------------------------------------------------
def fix_workbook(path, run_folder):
    path = Path(path)
    book = load_workbook(path)
    before = worksheet_values(book)

    temporary = path.with_name(path.stem + ".chart_check.xlsx")

    try:
        expected_charts = format_report_charts(
            book,
            is_ross=path.name.startswith("GW Ross"),
            run_folder=run_folder,
        )

        after = worksheet_values(book)

        # Additions are allowed, but existing values must not change.
        for key, value in before.items():
            if key not in after or after[key] != value:
                raise ValueError(
                    f"Existing worksheet value changed: {key}"
                )

        backup_folder = path.parent / "chart_format_backups"
        backup_folder.mkdir(exist_ok=True)

        backup = backup_folder / (
            path.stem
            + "_"
            + datetime.now().strftime("%Y%m%d_%H%M%S_%f")
            + path.suffix
        )

        shutil.copy2(path, backup)
        book.save(temporary)

    finally:
        book.close()

    check = load_workbook(temporary)

    try:
        saved_values = worksheet_values(check)

        difference_count = print_cell_differences(
            after,
            saved_values,
        )

        if difference_count:
            raise ValueError(
                f"{path.name}: {difference_count} saved-cell "
                "differences. Original workbook was not replaced. "
                f"Temporary file: {temporary}"
            )

        saved_charts = sum(
            len(sheet._charts)
            for sheet in check.worksheets
        )

        if saved_charts != expected_charts:
            raise ValueError(
                f"Saved chart count differs: {path.name}. "
                "Original workbook was not replaced."
            )

    finally:
        check.close()

    temporary.replace(path)

    print(f"\nUpdated: {path.name}")
    print(f"Charts retained/created: {expected_charts}")
    print("Existing worksheet values verified unchanged.")
    print("Monthly Energy stacked chart included.")
    print(f"Backup: {backup}")


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="Format WinPM charts and add monthly Energy charts."
    )
    parser.add_argument("--run", required=True)
    args = parser.parse_args()

    run_folder = Path(args.run).resolve()
    report_folder = run_folder / "reports"

    files = sorted(
        path
        for path in report_folder.glob("*.xlsx")
        if not path.name.startswith("~$")
        and not any(
            marker in path.name
            for marker in [
                ".checking.", ".chart_check.", ".enhancing."
            ]
        )
        and (
            path.name.startswith("GW_Cogen_Demand_and_Production_")
            or path.name.startswith("GW Ross & SEH Loads_")
        )
    )

    if not files:
        raise FileNotFoundError(
            f"No generated reports found in:\n{report_folder}"
        )

    for path in files:
        fix_workbook(path, run_folder)

    print("\nChart formatting and monthly Energy charts completed.")