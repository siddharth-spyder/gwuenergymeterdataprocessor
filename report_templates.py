from pathlib import Path
import re

from openpyxl import load_workbook

from config import RAW_ROOT


COGEN_SHEETS = [
    "kW",
    "kW-Monthly",
    "kW-DailyPivot",
    "kW-MonthlyPivot",
    "kWh",
    "kWh-Monthly",
    "Legend",
]

ROSS_SHEETS = [
    "kW",
    "kW-Monthly",
    "kW-DailyPivot",
    "kW-MonthlyPivot",
]

COGEN_TEMPLATE_PATTERN = re.compile(
    r"GW_Cogen_Demand_and_Production_2026_Jan_Aug_"
    r"layout_.*\.xlsx",
    flags=re.IGNORECASE,
)

ROSS_TEMPLATE_NAME = (
    "GW Ross & SEH Loads FY17-21_2021-01-01.xlsx"
)


def find_template(kind, explicit_path=None):
    if explicit_path:
        path = Path(explicit_path).expanduser().resolve()

        if not path.is_file():
            raise FileNotFoundError(path)

        return path

    # Search the app folder, including the copied WinPM source tree.
    search_root = Path(__file__).resolve().parent

    candidates = []

    for path in search_root.rglob("*.xlsx"):
        if path.name.startswith("~$"):
            continue

        if any(
            part.lower() in {".venv", "__pycache__"}
            or part.lower().startswith("backup")
            for part in path.relative_to(search_root).parts[:-1]
        ):
            continue

        matches = (
            bool(COGEN_TEMPLATE_PATTERN.fullmatch(path.name))
            if kind == "cogen"
            else path.name.casefold() == ROSS_TEMPLATE_NAME.casefold()
        )

        if matches:
            candidates.append(path.resolve())

    # RAW_ROOT may be outside the app folder.
    raw_root = Path(RAW_ROOT).resolve()

    if (
        raw_root.is_dir()
        and raw_root != search_root
        and search_root not in raw_root.parents
    ):
        for path in raw_root.rglob("*.xlsx"):
            if path.name.startswith("~$"):
                continue

            matches = (
                bool(COGEN_TEMPLATE_PATTERN.fullmatch(path.name))
                if kind == "cogen"
                else path.name.casefold() == ROSS_TEMPLATE_NAME.casefold()
            )

            if matches:
                candidates.append(path.resolve())

    candidates = sorted(set(candidates))

    if len(candidates) != 1:
        print(f"\n{kind.upper()} template candidates:")

        for path in candidates:
            print(" ", path)

        raise ValueError(
            f"Expected one original {kind} template; "
            f"found {len(candidates)}. "
            f"Supply its path with --{kind}."
        )

    return candidates[0]


def chart_title(chart):
    if chart.title is None:
        return "(no title)"

    text = [
        element.text
        for element in chart.title.to_tree().iter()
        if element.tag.rsplit("}", 1)[-1] == "t"
        and element.text
    ]

    return " ".join(text) or "(no plain-text title)"


def inspect_template(path, required_sheets):
    book = load_workbook(
        path,
        read_only=False,
        data_only=False,
    )

    try:
        missing = [
            name for name in required_sheets
            if name not in book.sheetnames
        ]

        if missing:
            raise ValueError(
                f"{path.name}: missing sheets {missing}"
            )

        print(f"\nTEMPLATE: {path}")
        print("Sheets:", book.sheetnames)

        summary = {}

        for name in required_sheets:
            sheet = book[name]

            print(
                f"\n{name} | Charts: {len(sheet._charts)} | "
                f"Freeze panes: {sheet.freeze_panes}"
            )

            summary[name] = {
                "charts": len(sheet._charts),
                "rows": sheet.max_row,
                "columns": sheet.max_column,
            }

            for index, chart in enumerate(sheet._charts, start=1):
                print(
                    f"  Chart {index}: "
                    f"{type(chart).__name__} | "
                    f"{chart_title(chart)}"
                )

            if name in {"kW-Monthly", "kWh-Monthly"}:
                print(
                    "  Row 5 headers:",
                    [
                        sheet.cell(5, column).value
                        for column in range(
                            1, min(sheet.max_column, 19) + 1
                        )
                    ],
                )

        return summary

    finally:
        book.close()


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="Inspect original WinPM Excel layout templates."
    )
    parser.add_argument(
        "--cogen",
        help="Full path to the original Cogen layout workbook.",
    )
    parser.add_argument(
        "--ross",
        help="Full path to the original Ross/SEH layout workbook.",
    )
    args = parser.parse_args()

    cogen_path = find_template("cogen", args.cogen)
    ross_path = find_template("ross", args.ross)

    inspect_template(cogen_path, COGEN_SHEETS)
    inspect_template(ross_path, ROSS_SHEETS)

    print("\nTemplate inspection completed.")
    print("No template values, charts or files were changed.")