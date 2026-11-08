"""Rebuild the IMPort programs in dist/.

    python build_exe.py              rebuild now
    python build_exe.py --if-changed rebuild only if a source file is newer than the exe (used by the Stop hook)

Makes, in this order:
  dist/IMPort.exe        one-file copy (slower to start; runs from anywhere, e.g. a pen drive)
  dist/onedir/IMPort/    the same program unpacked (starts fast; this is what the installer ships)
  dist/IMPort-Setup.exe  the installer (needs Inno Setup 6)
Both programs open IMPort in its own window, with no terminal.

Builds in a private virtualenv (.venv-build) holding only the tool's own dependencies; building from the
machine's main Python bundles torch, transformers etc. and balloons the exe to 250 MB+.
"""
import glob, os, re, shutil, subprocess, sys, time

HERE = os.path.dirname(os.path.abspath(__file__))
EXE = os.path.join(HERE, "dist", "IMPort.exe")
SETUP = os.path.join(HERE, "dist", "IMPort-Setup.exe")
VENV = os.path.join(HERE, ".venv-build")
PY = os.path.join(VENV, "Scripts", "python.exe")
SOURCES = ["app.py", "tally.py", "updater.py", "ui.html", "template.xlsx", "requirements.txt", "fonts", "brand",
           "installer"]
LOG = os.path.join(HERE, "build", "build.log")


def newest_source():
    times = []
    for s in SOURCES:
        p = os.path.join(HERE, s)
        for root, _, files in os.walk(p) if os.path.isdir(p) else [(HERE, None, [s])]:
            times += [os.path.getmtime(os.path.join(root, f)) for f in files if os.path.exists(os.path.join(root, f))]
    return max(times)


def inno():
    """Find ISCC.exe, the Inno Setup compiler."""
    for base in (os.environ.get("ProgramFiles(x86)"), os.environ.get("ProgramFiles"),
                 os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs")):
        p = os.path.join(base or "", "Inno Setup 6", "ISCC.exe")
        if os.path.exists(p):
            return p
    sys.exit("Inno Setup 6 is needed to build the installer: winget install JRSoftware.InnoSetup")


def version():
    return re.search(r'^VERSION = "([^"]+)"', open(os.path.join(HERE, "updater.py"), encoding="utf-8").read(), re.M).group(1)


def main():
    if "--if-changed" in sys.argv and all(os.path.exists(f) and os.path.getmtime(f) >= newest_source() for f in (EXE, SETUP)):
        return
    os.makedirs(os.path.dirname(LOG), exist_ok=True)
    try:
        build()
    except subprocess.CalledProcessError:
        print(open(LOG, encoding="utf-8", errors="replace").read()[-4000:])  # the build log is otherwise only a file, which CI can't show
        raise
    print(f"rebuilt {EXE} and {SETUP}")


def build():
    with open(LOG, "w", encoding="utf-8") as log:
        run = lambda *a: subprocess.run(a, cwd=HERE, stdout=log, stderr=subprocess.STDOUT, check=True)
        log.write(f"build started {time.ctime()}\n")
        log.flush()
        if not os.path.exists(PY):
            run(sys.executable, "-m", "venv", VENV)
            run(PY, "-m", "pip", "install", "-q", "-r", "requirements.txt", "pyinstaller")
        subprocess.run(["taskkill", "/F", "/IM", "IMPort.exe"], capture_output=True)  # a running copy locks the file
        shutil.rmtree(os.path.join("dist", "onedir"), ignore_errors=True)

        def pyinstaller(mode, dist, work):
            run(PY, "-m", "PyInstaller", "--noconfirm", mode, "--noconsole", "--name", "IMPort",
                "--icon", f"{HERE}/brand/import.ico",
                "--add-data", f"{HERE}/ui.html;.", "--add-data", f"{HERE}/template.xlsx;.", "--add-data", f"{HERE}/fonts;fonts",
                "--exclude-module", "tkinter", "--distpath", dist, "--workpath", os.path.join("build", work),
                "--specpath", os.path.join("build", work), "app.py")

        pyinstaller("--onefile", "dist", "pyi-onefile")
        pyinstaller("--onedir", os.path.join("dist", "onedir"), "pyi-onedir")
        run(inno(), f"/DVersion={version()}", os.path.join("installer", "IMPort.iss"))
        log.write(f"build finished {time.ctime()}\n")
    print(f"rebuilt {EXE} and {SETUP}")


if __name__ == "__main__":
    main()
