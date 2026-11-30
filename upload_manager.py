from pathlib import Path
from collections import defaultdict
from contextlib import contextmanager
import hashlib
import os
import tempfile
import shutil

from config import RAW_ROOT, OUTPUT_ROOT, REPORT_METERS, load_paths
from inventory import inventory_reports, identify_report, identify_period
from excel_reader import inspect_workbook


def hash_bytes(data):
    return hashlib.sha256(data).hexdigest()


def hash_file(path):
    digest = hashlib.sha256()

    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)

    return digest.hexdigest()


@contextmanager
def upload_lock(year):
    _, output_root = load_paths()
    folder = Path(output_root) / str(year)
    folder.mkdir(parents=True, exist_ok=True)
    lock = folder / ".processing.lock"

    try:
        descriptor = os.open(
            lock,
            os.O_CREAT | os.O_EXCL | os.O_WRONLY,
        )
    except FileExistsError as error:
        raise RuntimeError(
            "This year is already processing or has an unresolved lock."
        ) from error

    try:
        with os.fdopen(descriptor, "w", encoding="utf-8") as handle:
            handle.write(f"UPLOAD PID={os.getpid()}\n")

        yield

    finally:
        if not (folder / ".upload_recovery_required").exists():
            lock.unlink(missing_ok=True)


def save_uploaded_reports(
    year,
    month,
    uploaded_files,
    replace_existing=False,
):
    """
    uploaded_files: iterable of (original_filename, file_bytes).

    Returns one result for each report group.
    Does not start the processing pipeline.
    """
    global RAW_ROOT, OUTPUT_ROOT
    RAW_ROOT, OUTPUT_ROOT = load_paths()
    year = int(year)
    month = int(month)

    if not 2000 <= year <= 2100:
        raise ValueError("Reporting year must be between 2000 and 2100.")

    if not 1 <= month <= 12:
        raise ValueError("Month must be between 1 and 12.")

    period = f"{year}-{month:02d}"
    incoming = {}

    for filename, data in uploaded_files:
        if (
            "/" in filename
            or "\\" in filename
            or Path(filename).name != filename
            or filename.startswith("~$")
        ):
            raise ValueError(f"Invalid upload filename: {filename}")

        if Path(filename).suffix.lower() not in {".xls", ".xlsx"}:
            raise ValueError(f"Unsupported file type: {filename}")

        report = identify_report(filename)

        if report not in REPORT_METERS:
            raise ValueError(f"Unrecognized Tabular Report: {filename}")

        if report in incoming:
            raise ValueError(
                f"Upload only one file for {report}."
            )

        if not data:
            raise ValueError(f"Empty upload: {filename}")

        # A filename containing a month must agree with the selection.
        identified_year, identified_month, issues = identify_period(
            Path(str(year)) / period / filename
        )

        if issues or identified_year != year or identified_month != period:
            raise ValueError(
                f"{filename}: selected month conflicts with its name. "
                + "; ".join(issues)
            )

        incoming[report] = {
            "filename": filename,
            "data": data,
            "hash": hash_bytes(data),
        }

    missing = set(REPORT_METERS) - set(incoming)

    if missing:
        raise ValueError(
            "Upload all three report groups. Missing: "
            + ", ".join(sorted(missing))
        )

    with upload_lock(year):
        existing_by_group = defaultdict(list)

        for record in inventory_reports(year=year):
            if record["month"] == period:
                existing_by_group[record["report_type"]].append(record)

        month_folder = Path(RAW_ROOT) / str(year) / period
        month_folder.mkdir(parents=True, exist_ok=True)

        # Staged filenames do not contain "Tabular", so inventory
        # will not mistake them for source reports.
        transaction = Path(tempfile.mkdtemp(
            prefix=".upload_",
            dir=month_folder,
        ))

        changes = []
        results = []
        recovery_required = False

        try:
            # Validate the entire batch before replacing any source.
            for index, (report, item) in enumerate(incoming.items()):
                staged = transaction / (
                    f"new_{index}" + Path(item["filename"]).suffix.lower()
                )
                staged.write_bytes(item["data"])

                record = {
                    "path": staged,
                    "relative_path": item["filename"],
                    "month": period,
                    "report_type": report,
                }

                sheets = inspect_workbook(record)
                data_sheets = [
                    sheet for sheet in sheets
                    if sheet["header"] is not None
                ]

                if not data_sheets:
                    raise ValueError(
                        f"{item['filename']}: no Timestamp header found."
                    )

                for sheet in data_sheets:
                    if sheet["header"]["issues"]:
                        raise ValueError(
                            f"{item['filename']}: "
                            + "; ".join(sheet["header"]["issues"])
                        )

                existing = existing_by_group[report]

                if len(existing) > 1:
                    raise ValueError(
                        f"{period}: multiple existing versions for {report}. "
                        "Resolve them before uploading a replacement."
                    )

                if existing:
                    target = Path(existing[0]["path"])

                    if hash_file(target) == item["hash"]:
                        results.append({
                            "Report group": report,
                            "Action": "Unchanged - skipped",
                            "File": str(target),
                        })
                        continue

                    if not replace_existing:
                        raise ValueError(
                            f"{report} already exists with different contents. "
                            "Select the replacement checkbox to replace it."
                        )

                    if target.suffix.lower() != Path(item["filename"]).suffix.lower():
                        raise ValueError(
                            "Replacement format differs from the existing file. "
                            "Use the same Excel format or review the source paths manually."
                        )
                    action = "Replaced"

                else:
                    target = month_folder / item["filename"]

                    if target.exists():
                        raise FileExistsError(target)

                    action = "Added"

                changes.append({
                    "staged": staged,
                    "target": target,
                    "old": transaction / f"old_{index}.bin",
                    "hash": item["hash"],
                    "report": report,
                    "action": action,
                    "old_moved": False,
                    "new_moved": False,
                })

            try:
                for change in changes:
                    if change["target"].exists():
                        change["target"].rename(change["old"])
                        change["old_moved"] = True

                    change["staged"].rename(change["target"])
                    change["new_moved"] = True

                    if hash_file(change["target"]) != change["hash"]:
                        raise ValueError("Uploaded file verification failed.")

            except Exception as original_error:
                # Try every restoration even if one restoration fails.
                rollback_errors = []
                for change in reversed(changes):
                    try:
                        if change["new_moved"]:
                            change["target"].unlink(missing_ok=True)
                        if change["old_moved"]:
                            change["old"].rename(change["target"])
                    except Exception as rollback_error:
                        rollback_errors.append(
                            f"{change['target']}: {rollback_error}"
                        )
                if rollback_errors:
                    recovery_required = True
                    raise RuntimeError(
                        "Upload failed and source restoration was incomplete. "
                        f"Recovery files retained at {transaction}. "
                        "Do not process this year until recovery is resolved. "
                        + "; ".join(rollback_errors)
                    ) from original_error
                raise

            for change in changes:
                results.append({
                    "Report group": change["report"],
                    "Action": change["action"],
                    "File": str(change["target"]),
                })

            return results

        finally:
            if not recovery_required:
                shutil.rmtree(transaction)
            # Keep the year locked if automatic source recovery failed.
            # upload_lock sees this marker and leaves its lock in place.
            else:
                (Path(OUTPUT_ROOT) / str(year) / ".upload_recovery_required").write_text(
                    str(transaction), encoding="utf-8"
                )


if __name__ == "__main__":
    print("Upload manager imported successfully.")
    print("No files uploaded, replaced or processed.")