from pathlib import Path
import json
import os
import socket
import subprocess
import sys
import time
import tkinter as tk
from tkinter import messagebox
from urllib.request import urlopen
import webbrowser


APP_FOLDER = Path(__file__).resolve().parent

STATE_FOLDER = (
    Path(os.environ.get("LOCALAPPDATA", str(Path.home())))
    / "WinPMProcessor"
)


def main():
    if os.name != "nt":
        raise SystemExit("This launcher requires Windows.")

    import msvcrt

    STATE_FOLDER.mkdir(parents=True, exist_ok=True)

    lock_file = STATE_FOLDER / "launcher.lock"
    service_file = STATE_FOLDER / "service.json"
    log_file = STATE_FOLDER / "launcher.log"

    lock = lock_file.open("a+b")
    lock.seek(0, 2)

    if lock.tell() == 0:
        lock.write(b"0")
        lock.flush()

    lock.seek(0)

    try:
        msvcrt.locking(
            lock.fileno(),
            msvcrt.LK_NBLCK,
            1,
        )

    except OSError:
        lock.close()

        # Reopen the existing application instead of starting another.
        for _ in range(30):
            try:
                service = json.loads(
                    service_file.read_text(encoding="utf-8")
                )

                address = service["url"]

                with urlopen(
                    address + "/_stcore/health",
                    timeout=1,
                ) as response:
                    if response.status == 200:
                        webbrowser.open(address)
                        return

            except Exception:
                time.sleep(0.2)

        root = tk.Tk()
        root.withdraw()

        messagebox.showinfo(
            "WinPM Processor",
            "WinPM is already starting or running. "
            "Check its launcher window.",
        )

        root.destroy()
        return

    root = tk.Tk()
    root.title("WinPM Processor")
    root.geometry("490x240")
    root.resizable(False, False)

    status = tk.StringVar(value="Starting WinPM Processor...")

    tk.Label(
        root,
        text="WinPM Processor",
        font=("Segoe UI", 18, "bold"),
    ).pack(pady=(20, 10))

    tk.Label(
        root,
        textvariable=status,
        wraplength=450,
    ).pack(pady=8)

    tk.Label(
        root,
        text="Keep this window open while using the app.",
    ).pack()

    process = None
    log_handle = None
    address = None
    browser_opened = False
    started = time.monotonic()

    def open_browser():
        if address and process and process.poll() is None:
            webbrowser.open(address)

    def close_application():
        if process and process.poll() is None:
            try:
                from config import load_paths

                _, output_folder = load_paths()

                locks = list(
                    Path(output_folder).glob("*/.processing.lock")
                )

                if locks:
                    messagebox.showwarning(
                        "Processing or recovery pending",
                        "A processing lock exists. Finish processing "
                        "or resolve the reported issue before closing.",
                    )
                    return

            except Exception as error:
                messagebox.showerror(
                    "Cannot check processing state",
                    str(error),
                )
                return

            confirmed = messagebox.askyesno(
                "Close WinPM",
                "Make sure no upload or processing is running.\n\n"
                "Close WinPM now?",
            )

            if not confirmed:
                return

            process.terminate()

            try:
                process.wait(timeout=10)

            except subprocess.TimeoutExpired:
                messagebox.showwarning(
                    "Still closing",
                    "WinPM has not closed yet. "
                    "Please wait and try again.",
                )
                return

        root.destroy()

    buttons = tk.Frame(root)
    buttons.pack(pady=20)

    browser_button = tk.Button(
        buttons,
        text="Open app in browser",
        command=open_browser,
        state="disabled",
    )

    browser_button.pack(side="left", padx=8)

    tk.Button(
        buttons,
        text="Close WinPM",
        command=close_application,
    ).pack(side="left", padx=8)

    root.protocol("WM_DELETE_WINDOW", close_application)

    def poll_startup():
        nonlocal browser_opened

        if process.poll() is not None:
            status.set(
                f"WinPM stopped. Check the diagnostic log:\n{log_file}"
            )
            browser_button.config(state="disabled")
            return

        try:
            with urlopen(
                address + "/_stcore/health",
                timeout=0.5,
            ) as response:
                ready = response.status == 200

        except Exception:
            ready = False

        if ready:
            service_file.write_text(
                json.dumps({"url": address}),
                encoding="utf-8",
            )

            status.set("WinPM is running on this laptop.")
            browser_button.config(state="normal")

            if not browser_opened:
                browser_opened = True
                webbrowser.open(address)

            return

        if time.monotonic() - started > 90:
            status.set(
                "Startup is taking longer than expected.\n"
                f"Diagnostic log: {log_file}"
            )

        root.after(700, poll_startup)

    try:
        if not (APP_FOLDER / "app.py").is_file():
            raise FileNotFoundError(
                "Place launcher.py beside app.py."
            )

        python_executable = (
            Path(sys.executable).with_name("python.exe")
        )

        with socket.socket() as probe:
            probe.bind(("127.0.0.1", 0))
            port = probe.getsockname()[1]

        address = f"http://127.0.0.1:{port}"

        # Replace the previous launcher log instead of accumulating logs.
        log_handle = log_file.open("w", encoding="utf-8")

        environment = os.environ.copy()
        environment["PYTHONIOENCODING"] = "utf-8"

        process = subprocess.Popen(
            [
                str(python_executable),
                "-m",
                "streamlit",
                "run",
                str(APP_FOLDER / "app.py"),
                "--server.address",
                "127.0.0.1",
                "--server.port",
                str(port),
                "--server.headless",
                "true",
                "--server.fileWatcherType",
                "none",
                "--browser.gatherUsageStats",
                "false",
            ],
            cwd=str(APP_FOLDER),
            stdout=log_handle,
            stderr=subprocess.STDOUT,
            env=environment,
            creationflags=subprocess.CREATE_NO_WINDOW,
        )

        root.after(200, poll_startup)
        root.mainloop()

    except Exception as error:
        messagebox.showerror(
            "WinPM startup failed",
            str(error),
        )

    finally:
        if process and process.poll() is None:
            process.terminate()

        if log_handle:
            log_handle.close()

        service_file.unlink(missing_ok=True)
        lock.close()


if __name__ == "__main__":
    main()