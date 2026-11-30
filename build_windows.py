from pathlib import Path
import importlib.util
import os
import platform
import shutil
import subprocess
import sys

PROJECT = Path(__file__).resolve().parent
BUILD = PROJECT / 'portable_exe_build'
FILES = [
    'app.py', 'config.py', 'inventory.py', 'excel_reader.py',
    'timestamp_reader.py', 'measurement_reader.py', 'year_preparation.py',
    'coverage.py', 'counter_review.py', 'counter_decisions.py',
    'energy_calculations.py', 'demand_calculations.py', 'export_results.py',
    'cogen_report.py', 'ross_seh_report.py', 'chart_formatting.py',
    'run_manager.py', 'pipeline.py', 'upload_manager.py',
]
ENTRY = r'''
from pathlib import Path
import json, os, runpy, socket, subprocess, sys, time, webbrowser
from urllib.request import urlopen
import tkinter as tk
from tkinter import messagebox

ROOT = Path(__file__).resolve().parent
STATE = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "WinPMProcessor"


def worker():
    args = sys.argv[1:]
    if args and args[0] == "--serve":
        from streamlit.web import cli
        sys.argv = ["streamlit", "run", str(ROOT / "app.py"), *args[1:]]
        raise SystemExit(cli.main())
    # Compatibility with the existing app's folder-picker subprocess.
    if args and args[0] == "-c":
        if len(args) < 2:
            raise ValueError("Missing folder-picker code")
        sys.argv = ["-c", *args[2:]]
        exec(compile(args[1], "<local-subprocess>", "exec"), {"__name__": "__main__"})
        return True
    if args and args[0] == "-u":
        args = args[1:]
    if args and Path(args[0]).name == "pipeline.py":
        sys.argv = [str(ROOT / "pipeline.py"), *args[1:]]
        runpy.run_path(str(ROOT / "pipeline.py"), run_name="__main__")
        return True
    if args:
        raise ValueError("Unsupported WinPM launch arguments")
    return False


def launch():
    import msvcrt
    STATE.mkdir(parents=True, exist_ok=True)
    lock = (STATE / "launcher.lock").open("a+b")
    lock.seek(0, 2)
    if not lock.tell():
        lock.write(b"0")
        lock.flush()
    lock.seek(0)
    service = STATE / "service.json"
    try:
        msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
    except OSError:
        lock.close()
        for _ in range(30):
            try:
                url = json.loads(service.read_text())["url"]
                with urlopen(url + "/_stcore/health", timeout=1) as reply:
                    if reply.status == 200:
                        webbrowser.open(url)
                        return
            except Exception:
                time.sleep(.2)
        messagebox.showinfo("WinPM", "WinPM is already starting. Check its launcher window.")
        return
    root = tk.Tk()
    root.title("WinPM Processor")
    root.geometry("500x230")
    status = tk.StringVar(value="Starting WinPM...")
    tk.Label(root, text="WinPM Processor", font=("Segoe UI", 18, "bold")).pack(pady=15)
    tk.Label(root, textvariable=status, wraplength=470).pack(pady=10)
    tk.Label(root, text="Finish processing before closing this window.").pack()
    process = None
    log = None
    url = None

    def stop():
        if process and process.poll() is None:
            try:
                from config import load_paths
                _, output = load_paths()
                if any(Path(output).glob("*/.processing.lock")):
                    messagebox.showwarning("WinPM", "Processing or recovery is pending. Resolve it before closing.")
                    return
            except Exception as error:
                messagebox.showerror("WinPM", str(error))
                return
            if not messagebox.askyesno("Close WinPM", "Confirm that no upload or processing is running. Close WinPM?"):
                return
            process.terminate()
            try:
                process.wait(timeout=10)
            except subprocess.TimeoutExpired:
                messagebox.showwarning("WinPM", "Still closing. Wait and try again.")
                return
        root.destroy()

    open_button = tk.Button(root, text="Open app in browser", state="disabled", command=lambda: webbrowser.open(url))
    open_button.pack(pady=8)
    tk.Button(root, text="Close WinPM", command=stop).pack()
    root.protocol("WM_DELETE_WINDOW", stop)
    try:
        with socket.socket() as probe:
            probe.bind(("127.0.0.1", 0))
            port = probe.getsockname()[1]
        url = f"http://127.0.0.1:{port}"
        log = (STATE / "launcher.log").open("w", encoding="utf-8")
        process = subprocess.Popen(
            [sys.executable, "--serve", "--server.address", "127.0.0.1",
             "--server.port", str(port), "--global.developmentMode", "false",
             "--server.headless", "true",
             "--server.fileWatcherType", "none", "--browser.gatherUsageStats", "false"],
            cwd=ROOT, stdout=log, stderr=subprocess.STDOUT,
            creationflags=subprocess.CREATE_NO_WINDOW,
            env={**os.environ, "PYTHONIOENCODING": "utf-8"},
        )
        def poll():
            if process.poll() is not None:
                status.set(f"Startup failed. Log: {STATE / 'launcher.log'}")
                return
            try:
                with urlopen(url + "/_stcore/health", timeout=.5) as reply:
                    ready = reply.status == 200
            except Exception:
                ready = False
            if ready:
                service.write_text(json.dumps({"url": url}), encoding="utf-8")
                status.set("WinPM is running on this laptop.")
                open_button.config(state="normal")
                webbrowser.open(url)
            else:
                root.after(700, poll)
        root.after(200, poll)
        root.mainloop()
    finally:
        if process and process.poll() is None:
            process.terminate()
        if log:
            log.close()
        service.unlink(missing_ok=True)
        lock.close()


if __name__ == "__main__":
    import multiprocessing
    multiprocessing.freeze_support()
    if not worker():
        launch()
'''


def main():
    if os.name != 'nt' or platform.machine().lower() not in {'amd64', 'x86_64'}:
        raise SystemExit('Build on Windows x64.')
    if importlib.util.find_spec('PyInstaller') is None:
        raise SystemExit('First run: .\\.venv\\Scripts\\python.exe -m pip install pyinstaller')
    for name in FILES + ['templates/cogen_template.xlsx', 'templates/ross_seh_template.xlsx']:
        if not (PROJECT / name).is_file():
            raise FileNotFoundError(PROJECT / name)
    if BUILD.exists():
        raise SystemExit('portable_exe_build already exists. Move it aside before rebuilding.')
    source = BUILD / 'source'
    source.mkdir(parents=True)
    for name in FILES:
        shutil.copy2(PROJECT / name, source / name)
    (source / 'templates').mkdir()
    for name in ['cogen_template.xlsx', 'ross_seh_template.xlsx']:
        shutil.copy2(PROJECT / 'templates' / name, source / 'templates' / name)
    entry = source / 'winpm_entry.py'
    entry.write_text(ENTRY, encoding='utf-8')
    command = [
        sys.executable, '-m', 'PyInstaller', '--noconfirm', '--clean',
        '--onedir', '--console', '--name', 'WinPM_Processor',
        '--distpath', str(BUILD / 'dist'), '--workpath', str(BUILD / 'work'),
        '--specpath', str(BUILD), '--paths', str(source),
    ]
    for name in FILES:
        command += ['--add-data', f'{source / name}{os.pathsep}.']
        if name != 'app.py':
            command += ['--hidden-import', Path(name).stem]
    command += ['--add-data', f'{source / "templates"}{os.pathsep}templates']
    for package in ['streamlit', 'pandas', 'numpy', 'openpyxl', 'xlrd', 'matplotlib', 'pyarrow', 'altair']:
        command += ['--collect-all', package]
    command += [str(entry)]
    print('Building the executable and bundled dependencies...')
    subprocess.run(command, cwd=PROJECT, check=True)
    package = BUILD / 'dist' / 'WinPM_Processor'
    # Keep console support for pipeline output; VBS hides the launch console.
    (package / 'Start_WinPM.vbs').write_text(
        'Set s = CreateObject("WScript.Shell")\n'
        'Set f = CreateObject("Scripting.FileSystemObject")\n'
        'p = f.BuildPath(f.GetParentFolderName(WScript.ScriptFullName), "WinPM_Processor.exe")\n'
        's.Run Chr(34) & p & Chr(34), 0, False\n', encoding='utf-8')
    (package / 'READ_ME.txt').write_text(
        'Extract the entire ZIP. Keep _internal beside WinPM_Processor.exe.\n'
        'Double-click Start_WinPM.vbs. If VBS is blocked, use WinPM_Processor.exe.\n'
        'Select raw-data and separate results folders in the app.\n'
        'Finish processing and uploads before using Close WinPM.\n'
        'Python is included. Test this package on a second laptop before distribution.\n',
        encoding='utf-8')
    archive = shutil.make_archive(str(BUILD / 'WinPM_Processor_Windows'), 'zip',
                                  root_dir=package.parent, base_dir=package.name)
    print(f'\nCreated: {archive}')
    print('Build success is not a processing validation. Test the extracted package on Windows.')


if __name__ == '__main__':
    main()
