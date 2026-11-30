# config.py

from pathlib import Path
import json
import os
import tempfile

APP_FOLDER = Path(__file__).resolve().parent
SETTINGS_FILE = Path(os.environ.get(
    "WINPM_SETTINGS_FILE",
    str(Path(os.environ.get("LOCALAPPDATA", str(Path.home() / ".config")))
        / "WinPMProcessor" / "settings.json"),
))


def load_paths():
    if SETTINGS_FILE.exists():
        try:
            data = json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
            return Path(data["raw_root"]), Path(data["output_root"])
        except (OSError, ValueError, KeyError, TypeError) as error:
            raise ValueError(f"Cannot read folder settings: {SETTINGS_FILE}: {error}") from error
    return APP_FOLDER / "WinPM", APP_FOLDER / "WinPM_App_Results"


def validate_paths(raw_folder, output_folder):
    if not str(raw_folder).strip() or not str(output_folder).strip():
        raise ValueError("Select both folders.")
    raw = Path(raw_folder).expanduser().resolve()
    output = Path(output_folder).expanduser().resolve()
    if not raw.is_dir():
        raise ValueError(f"Raw data folder does not exist: {raw}")
    if output == raw or raw in output.parents or output in raw.parents:
        raise ValueError("Choose separate raw and results folders; neither may contain the other.")
    if output.exists() and not output.is_dir():
        raise ValueError("Results location must be a folder.")
    return raw, output


def save_paths(raw_folder, output_folder):
    raw, output = validate_paths(raw_folder, output_folder)
    SETTINGS_FILE.parent.mkdir(parents=True, exist_ok=True)
    descriptor, filename = tempfile.mkstemp(dir=SETTINGS_FILE.parent, suffix=".tmp")
    try:
        with os.fdopen(descriptor, "w", encoding="utf-8") as handle:
            json.dump({"raw_root": str(raw), "output_root": str(output)}, handle, indent=2)
        os.replace(filename, SETTINGS_FILE)
    finally:
        Path(filename).unlink(missing_ok=True)
    return raw, output


RAW_ROOT, OUTPUT_ROOT = load_paths()

# ------------------------------------------------------------
# Expected report groups and meters
# ------------------------------------------------------------

REPORT_METERS = {
    "IC / Cogen": (
        "15KV_MVS_SCE2.IC1",
        "15KV_MVS_SEC4.IC2",
        "15KV_MVS_SCE9.IC3",
        "15KV_MVS_SCE7.COGEN",
        "15KV_MVS_SCE5.GEN_STEAM",
    ),
    "Ross Hall": (
        "15KV_MVS_SCE2.F02",
        "15KV_MVS_SEC4.F06",
        "15KV_MVS_SEC4.F07",
        "15KV_MVS_SCE9.F09",
        "15KV_MVS_SCE9.F10",
    ),
    "SEH & Chiller": (
        "15KV_MVS_SCE2.F01",
        "15KV_MVS_SCE9.F08",
        "15KV_MVS_SCE9.F11",
        "15KV_MVS_SEC4.F05",
    ),
}

# Display names; original meter tags remain in processed data.
METER_LABELS = {
    meter: meter.rsplit(".", 1)[-1]
    for meters in REPORT_METERS.values()
    for meter in meters
}

DEMAND_GROUPS = {
    "PEPCO": ("IC1", "IC2", "IC3"),
    "Cogen": ("COGEN", "GEN_STEAM"),
    "Ross": ("F02", "F06", "F07", "F09", "F10"),
    "SEH": ("F01", "F11"),
    "Chillers": ("F05", "F08"),
}


# ------------------------------------------------------------
# Source measurements
# ------------------------------------------------------------

MEASUREMENT_FIELDS = {
    "Block Demand Real Power (kW)": "demand_kw",
    "Real Energy Into the Load (kWh)": "energy_into_kwh",
    "Real Energy Out of the Load (kWh)": "energy_out_kwh",
    "Real Energy Total (kWh)": "energy_total_kwh",
    "Real Energy (kWh)": "energy_net_kwh",
    "Real Energy Into the Load Interval (kWh)": "energy_into_interval_kwh",
    "Real Energy Out of the Load Interval (kWh)": "energy_out_interval_kwh",
    "Real Power High (kW)": "demand_high_kw",
    "Real Power Low (kW)": "demand_low_kw",
    "Real Power Mean (kW)": "demand_mean_kw",
}


# ------------------------------------------------------------
# Processing settings
# ------------------------------------------------------------

SUPPORTED_EXTENSIONS = {".xls", ".xlsx"}
HEADER_SCAN_ROWS = 120

EXPECTED_INTERVAL_MINUTES = {
    "IC / Cogen": 15,
    "Ross Hall": 30,
    "SEH & Chiller": 30,
}

# Candidate rollover settings, not automatic approval.
# Later code must check supporting evidence before applying a correction.
COUNTER_MODULUS_KWH = 10_000_000
ROLLOVER_DEMAND_REVIEW_LIMIT_KWH = 1.0


# ------------------------------------------------------------
# Configuration check - read-only
# ------------------------------------------------------------

def check_config():
    global RAW_ROOT, OUTPUT_ROOT
    RAW_ROOT, OUTPUT_ROOT = load_paths()
    validate_paths(RAW_ROOT, OUTPUT_ROOT)
    if not RAW_ROOT.is_dir():
        raise FileNotFoundError(
            f"Raw WinPM folder does not exist:\n{RAW_ROOT}"
        )

    raw = RAW_ROOT.resolve()
    output = OUTPUT_ROOT.resolve()

    if output == raw or raw in output.parents:
        raise ValueError(
            "OUTPUT_ROOT must be outside the raw WinPM folder."
        )

    all_meters = [
        meter
        for meters in REPORT_METERS.values()
        for meter in meters
    ]

    if len(all_meters) != len(set(all_meters)):
        raise ValueError("A meter appears in multiple report groups.")

    known_labels = set(METER_LABELS.values())

    for group, members in DEMAND_GROUPS.items():
        unknown = set(members) - known_labels
        if unknown:
            raise ValueError(
                f"{group}: unknown meter labels: {sorted(unknown)}"
            )

    print("Configuration checks passed.")
    print(f"Raw folder: {RAW_ROOT}")
    print(f"Output folder: {OUTPUT_ROOT}")
    print(f"Report groups: {len(REPORT_METERS)}")
    print(f"Meters: {len(all_meters)}")
    print("No folders created and no files changed.")


if __name__ == "__main__":
    check_config()