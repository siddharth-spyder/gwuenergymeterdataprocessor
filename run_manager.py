from pathlib import Path
from contextlib import contextmanager
from dataclasses import dataclass
from datetime import datetime, timezone
import hashlib
import json
import os
import shutil
import tempfile


METADATA_FILE = "managed_run.json"


def file_hash(path):
    digest = hashlib.sha256()

    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)

    return digest.hexdigest()


def make_fingerprint(files, settings):
    """
    Identify source contents, code, templates and settings.

    The caller must include every processing dependency in files.
    Each entry is: (stable_label, file_path).
    """
    entries = []
    labels = set()

    for label, path in sorted(files, key=lambda item: item[0]):
        if label in labels:
            raise ValueError(f"Duplicate fingerprint label: {label}")

        labels.add(label)
        entries.append({
            "label": label,
            "sha256": file_hash(path),
        })

    payload = json.dumps(
        {"files": entries, "settings": settings},
        sort_keys=True,
        ensure_ascii=False,
        allow_nan=False,
    )

    return hashlib.sha256(payload.encode("utf-8")).hexdigest()


def current_is_reusable(current, fingerprint):
    metadata_path = current / METADATA_FILE

    if not metadata_path.is_file():
        return False

    try:
        metadata = json.loads(
            metadata_path.read_text(encoding="utf-8")
        )

        if metadata["fingerprint"] != fingerprint:
            return False

        if not metadata["outputs"]:
            return False

        for relative, expected_hash in metadata["outputs"].items():
            path = (current / relative).resolve()

            if current.resolve() not in path.parents:
                return False

            if not path.is_file() or file_hash(path) != expected_hash:
                return False

        return True

    except (OSError, ValueError, KeyError, TypeError):
        return False


@dataclass
class RunWorkspace:
    folder: Path
    reused: bool
    fingerprint: str
    year_folder: Path
    committed: bool = False

    def commit(self, required_files):
        """
        Call only AFTER CSV, workbook and chart checks have passed.

        required_files contains paths relative to the staging folder.
        """
        if self.reused:
            return self.folder

        if self.committed:
            raise RuntimeError("This run has already been committed.")

        required_files = list(required_files)

        if not required_files:
            raise ValueError("No verified output files supplied.")

        stage = self.folder.resolve()
        outputs = {}

        for relative in required_files:
            relative = Path(relative)

            if relative.is_absolute():
                raise ValueError("Output paths must be relative.")

            path = (stage / relative).resolve()

            if stage not in path.parents:
                raise ValueError(f"Output escapes staging folder: {relative}")

            if not path.is_file():
                raise FileNotFoundError(path)

            outputs[relative.as_posix()] = file_hash(path)

        metadata = {
            "fingerprint": self.fingerprint,
            "completed_utc": datetime.now(timezone.utc).isoformat(),
            "outputs": outputs,
        }

        (stage / METADATA_FILE).write_text(
            json.dumps(metadata, indent=2),
            encoding="utf-8",
        )

        current = self.year_folder / "current"
        backup = self.year_folder / "backup"
        displaced = self.year_folder / ".backup_pending_removal"

        if displaced.exists():
            raise RuntimeError(
                f"An interrupted update needs inspection:\n{displaced}"
            )

        moved_backup = False
        moved_current = False

        try:
            # Temporarily retain the older backup until promotion succeeds.
            if backup.exists():
                backup.rename(displaced)
                moved_backup = True

            if current.exists():
                current.rename(backup)
                moved_current = True

            stage.rename(current)

        except Exception:
            # Restore the existing versions if promotion fails.
            if moved_current and not current.exists():
                backup.rename(current)

            if moved_backup and not backup.exists():
                displaced.rename(backup)

            raise

        self.folder = current
        self.committed = True

        # New current and latest backup now exist.
        # Remove the obsolete backup rather than accumulating versions.
        if displaced.exists():
            shutil.rmtree(displaced)

        return current


@contextmanager
def managed_run(output_root, year, fingerprint):
    """
    Create a staging workspace or reuse unchanged verified results.

    Final structure:
      YEAR/current/
      YEAR/backup/

    Processing must not modify current directly.
    """
    year_folder = Path(output_root).resolve() / str(int(year))
    year_folder.mkdir(parents=True, exist_ok=True)

    lock = year_folder / ".processing.lock"

    try:
        descriptor = os.open(
            lock,
            os.O_CREAT | os.O_EXCL | os.O_WRONLY,
        )
    except FileExistsError as error:
        raise RuntimeError(
            f"A run is active, or an interrupted run left a lock:\n{lock}\n"
            "Confirm no processor is running before removing a stale lock."
        ) from error

    stage = None

    try:
        with os.fdopen(descriptor, "w", encoding="utf-8") as handle:
            handle.write(f"PID={os.getpid()}\n")

        if (year_folder / ".backup_pending_removal").exists():
            raise RuntimeError(
                "An interrupted promotion needs inspection before continuing."
            )

        current = year_folder / "current"

        if current_is_reusable(current, fingerprint):
            yield RunWorkspace(
                folder=current,
                reused=True,
                fingerprint=fingerprint,
                year_folder=year_folder,
            )
            return

        stage = Path(tempfile.mkdtemp(
            prefix=".staging_",
            dir=year_folder,
        ))

        workspace = RunWorkspace(
            folder=stage,
            reused=False,
            fingerprint=fingerprint,
            year_folder=year_folder,
        )

        yield workspace

        if not workspace.committed:
            raise RuntimeError(
                "Processing ended without committing verified outputs."
            )

    finally:
        try:
            if stage is not None and stage.exists():
                shutil.rmtree(stage)
        finally:
            lock.unlink(missing_ok=True)


def self_test():
    """Test retention and reuse without accessing real WinPM files."""
    with tempfile.TemporaryDirectory() as temporary:
        root = Path(temporary)

        def build(fingerprint, contents):
            with managed_run(root, 2026, fingerprint) as run:
                if run.reused:
                    return True

                (run.folder / "report.txt").write_text(
                    contents, encoding="utf-8"
                )
                run.commit(["report.txt"])
                return False

        # First successful result: current only.
        assert build("august", "January-August") is False
        year = root / "2026"
        assert not (year / "backup").exists()

        # Identical run: no processing or new backup.
        assert build("august", "unused") is True
        assert not (year / "backup").exists()

        # September replaces current; August becomes backup.
        assert build("september", "January-September") is False
        assert (year / "current" / "report.txt").read_text() == (
            "January-September"
        )
        assert (year / "backup" / "report.txt").read_text() == (
            "January-August"
        )

        # Failed processing preserves both existing versions.
        try:
            with managed_run(root, 2026, "failed") as run:
                (run.folder / "report.txt").write_text("incomplete")
                raise ValueError("Simulated processing failure")
        except ValueError:
            pass

        assert (year / "current" / "report.txt").read_text() == (
            "January-September"
        )
        assert (year / "backup" / "report.txt").read_text() == (
            "January-August"
        )

        # October replaces September; only September stays as backup.
        assert build("october", "January-October") is False
        assert (year / "backup" / "report.txt").read_text() == (
            "January-September"
        )

        folders = sorted(
            path.name for path in year.iterdir() if path.is_dir()
        )
        assert folders == ["backup", "current"]

    print("Run-manager tests passed.")
    print("Unchanged results reused.")
    print("One current result and one backup retained.")
    print("Failed processing preserved existing results.")
    print("Temporary test files removed.")
    print("Your WinPM files and existing outputs were not accessed.")


if __name__ == "__main__":
    self_test()