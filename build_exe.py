"""Rebuild dist/IMPCE Tally.exe.

    python build_exe.py              rebuild now
    python build_exe.py --if-changed rebuild only if a source file is newer than the exe (used by the Stop hook)

Builds in a private virtualenv (.venv-build) holding only the tool's own dependencies; building from the
machine's main Python bundles torch, transformers etc. and balloons the exe to 250 MB+.
"""
import os, subprocess, sys, time

HERE = os.path.dirname(os.path.abspath(__file__))
EXE = os.path.join(HERE, "dist", "IMPCE Tally.exe")
VENV = os.path.join(HERE, ".venv-build")
PY = os.path.join(VENV, "Scripts", "python.exe")
SOURCES = ["app.py", "tally.py", "ui.html", "template.xlsx", "requirements.txt", "static"]
LOG = os.path.join(HERE, "build", "build.log")


def newest_source():
    times = []
    for s in SOURCES:
        p = os.path.join(HERE, s)
        for root, _, files in os.walk(p) if os.path.isdir(p) else [(HERE, None, [s])]:
            times += [os.path.getmtime(os.path.join(root, f)) for f in files if os.path.exists(os.path.join(root, f))]
    return max(times)


def main():
    if "--if-changed" in sys.argv and os.path.exists(EXE) and os.path.getmtime(EXE) >= newest_source():
        return
    os.makedirs(os.path.dirname(LOG), exist_ok=True)
    with open(LOG, "w", encoding="utf-8") as log:
        run = lambda *a: subprocess.run(a, cwd=HERE, stdout=log, stderr=subprocess.STDOUT, check=True)
        log.write(f"build started {time.ctime()}\n")
        log.flush()
        if not os.path.exists(PY):
            run(sys.executable, "-m", "venv", VENV)
            run(PY, "-m", "pip", "install", "-q", "-r", "requirements.txt", "pyinstaller")
        subprocess.run(["taskkill", "/F", "/IM", "IMPCE Tally.exe"], capture_output=True)  # a running copy locks the file
        run(PY, "-m", "PyInstaller", "--noconfirm", "--onefile", "--name", "IMPCE Tally",
            "--add-data", f"{HERE}/ui.html;.", "--add-data", f"{HERE}/template.xlsx;.", "--add-data", f"{HERE}/static;static",
            "--exclude-module", "tkinter", "--distpath", "dist", "--workpath", os.path.join("build", "pyi"),
            "--specpath", "build", "app.py")
        log.write(f"build finished {time.ctime()}\n")
    print(f"rebuilt {EXE}")


if __name__ == "__main__":
    main()
