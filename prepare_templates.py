from pathlib import Path

from openpyxl import load_workbook


APP_FOLDER = Path(__file__).resolve().parent
TEMPLATE_FOLDER = APP_FOLDER / "templates"

REQUIRED_SHEETS = {
    "cogen": [
        "kW", "kW-Monthly", "kW-DailyPivot",
        "kW-MonthlyPivot", "kWh", "kWh-Monthly", "Legend",
    ],
    "ross": [
        "kW", "kW-Monthly", "kW-DailyPivot", "kW-MonthlyPivot",
    ],
}


def prepare_template(source, kind):
    source = Path(source).resolve()

    if not source.is_file():
        raise FileNotFoundError(source)

    output = TEMPLATE_FOLDER / (
        "cogen_template.xlsx"
        if kind == "cogen"
        else "ross_seh_template.xlsx"
    )

    if source == output.resolve():
        raise ValueError("Source and destination must be different.")

    if output.exists():
        raise FileExistsError(
            f"Template already exists:\n{output}\n"
            "It was not overwritten."
        )

    book = load_workbook(source)

    try:
        missing = [
            name for name in REQUIRED_SHEETS[kind]
            if name not in book.sheetnames
        ]

        if missing:
            raise ValueError(f"Missing template sheets: {missing}")

        # Keep only the sheets used by the report generator.
        for name in list(book.sheetnames):
            if name not in REQUIRED_SHEETS[kind]:
                del book[name]

        for sheet in book.worksheets:
            # Preserve formatting while clearing historical contents.
            for row in sheet:
                for cell in row:
                    if cell.__class__.__name__ == "MergedCell":
                        continue

                    cell.value = None
                    cell.comment = None
                    cell.hyperlink = None

            # Charts are created by the generators.
            sheet._charts.clear()
            sheet._images.clear()

            for table_name in list(sheet.tables):
                del sheet.tables[table_name]

            sheet.auto_filter.ref = None
            sheet.freeze_panes = None
            sheet.print_area = None

        TEMPLATE_FOLDER.mkdir(parents=True, exist_ok=True)
        temporary = output.with_suffix(".checking.xlsx")

        book.save(temporary)

    finally:
        book.close()

    check = load_workbook(temporary)

    try:
        if set(check.sheetnames) != set(REQUIRED_SHEETS[kind]):
            raise ValueError("Saved template sheet names differ.")

        for sheet in check.worksheets:
            if sheet._charts or sheet._images:
                raise ValueError("Old drawings remain in the template.")

            if any(
                cell.value is not None
                for row in sheet
                for cell in row
            ):
                raise ValueError("Historical cell values remain.")

    finally:
        check.close()

    temporary.replace(output)

    print(f"\nCreated: {output}")
    print("Historical cell values and charts removed.")
    print("Worksheet formatting retained.")
    print("Original workbook unchanged.")

    return output


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="Create reusable WinPM report layout templates."
    )
    parser.add_argument("--cogen", required=True)
    parser.add_argument("--ross", required=True)
    args = parser.parse_args()

    prepare_template(args.cogen, "cogen")
    prepare_template(args.ross, "ross")