"""Self-update for IMPort, from the public releases repo.

The code repo is private, so releases live in a separate public one. Each release holds two files:
IMPort-Setup.exe (the installer) and IMPort.exe (the single-file copy).
Only the version check goes out over the internet; no drawing or matrix ever leaves the PC.
The download must match the SHA-256 GitHub records for the release file, or it is refused.
"""
import hashlib, json, logging, os, re, subprocess, sys, tempfile, threading, time, urllib.error, urllib.parse, urllib.request

log = logging.getLogger("import")

VERSION = "1.6"
REPO = "Aditya20030420/IMPort-releases"
SETUP, PORTABLE = "IMPort-Setup.exe", "IMPort.exe"
CHECK_EVERY = 60  # seconds: one cheap request a minute, so an app left open all day still shows a new version
def update_dir():
    d = os.path.join(os.environ.get("LOCALAPPDATA") or tempfile.gettempdir(), "IMPort", "update")
    os.makedirs(d, exist_ok=True)
    return d


SETUP_TMP = os.path.join(update_dir(), "IMPort-Setup-update.exe")
# the update is only ever fetched from this project's own releases, over https; tests point these at a local server
ALLOWED = ("https://github.com/%s/releases/download/" % REPO,)
ALLOWED_HOSTS = ("github.com", "githubusercontent.com")
FAILED = os.path.join(tempfile.gettempdir(), "IMPort-update-failed.txt")  # written by the update script when it could not finish

# Tests may point these at a local server; a frozen exe never honours that.
API = "https://api.github.com/repos/%s/releases/latest" % REPO
if not getattr(sys, "frozen", False):
    API = os.environ.get("IMPORT_UPDATE_API", API)

_DEFAULT_API = API
LATEST_PAGE = "https://github.com/%s/releases/latest" % REPO  # redirects to .../releases/tag/vX.Y.Z


class _NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, *a, **k):
        return None


def latest_tag():
    """The newest release's tag, read from where the releases page redirects to. One small request that GitHub's API
    rate limit doesn't count, so it can run every minute. None if it can't be read."""
    try:
        req = urllib.request.Request(LATEST_PAGE, method="HEAD", headers={"User-Agent": "IMPort-updater"})
        urllib.request.build_opener(_NoRedirect).open(req, timeout=15)
    except urllib.error.HTTPError as e:
        m = re.search(r"/tag/(v?\d+(?:\.\d+)*)$", e.headers.get("Location") or "")
        if e.code in (301, 302, 303, 307, 308) and m:
            return m.group(1)
    except Exception:
        pass
    return None


STATE = {"available": False, "version": None, "url": None, "sha256": None, "error": None, "busy": False, "failed": None}
_lock = threading.Lock()


def installed():
    """True for a copy put in place by the installer (it leaves an uninstaller next to the program)."""
    return os.path.exists(os.path.join(os.path.dirname(sys.executable), "unins000.exe"))


def parse(tag):
    """'v1.4' / '1.4.2' -> (1, 4, 2); None if it isn't a version."""
    m = re.fullmatch(r"v?(\d+(?:\.\d+)*)", (tag or "").strip())
    return tuple(int(x) for x in m.group(1).split(".")) if m else None


def _get(url):
    req = urllib.request.Request(url, headers={"User-Agent": "IMPort-updater", "Accept": "application/vnd.github+json"})
    return urllib.request.urlopen(req, timeout=15)


def check():
    """Ask the releases repo for the newest version and record it in STATE."""
    if API == _DEFAULT_API:  # the cheap look first: nothing new means nothing more to ask
        tag = latest_tag()
        if tag and parse(tag) and parse(VERSION) and parse(tag) <= parse(VERSION):
            with _lock:
                STATE.update(error=None, available=False, version=tag.lstrip("v"))
            return
        if tag and STATE["available"] and tag.lstrip("v") == STATE["version"]:
            return  # already offered, nothing changed
    try:
        with _get(API) as r:
            rel = json.load(r)
        new, cur = parse(rel.get("tag_name")), parse(VERSION)
        want = SETUP if installed() else PORTABLE  # an installed copy updates through the installer
        asset = next((a for a in rel.get("assets", []) if a.get("name") == want), None)
        digest = (asset or {}).get("digest") or ""
        try:  # the last update attempt, if it did not finish
            with open(FAILED, encoding="utf-8", errors="replace") as f:
                failed = f.read().strip() or None
        except OSError:
            failed = None
        with _lock:
            STATE.update(error=None, version=rel.get("tag_name", "").lstrip("v"), failed=failed)
            newer = bool(new and cur and new > cur and asset)
            # Without a published checksum we can't verify the file, so don't offer a blind install.
            STATE.update(available=newer and digest.startswith("sha256:"),
                         url=asset and asset.get("browser_download_url"),
                         sha256=digest[7:] if digest.startswith("sha256:") else None)
            if newer and not digest.startswith("sha256:"):
                STATE["error"] = "A newer version exists but has no checksum; download it manually."
    except Exception as e:  # offline, rate-limited, repo missing: stay quiet, try again later
        if not isinstance(e, OSError):
            log.warning("update check failed: %s: %s", type(e).__name__, e)
        with _lock:
            STATE.update(available=False, error=None if isinstance(e, OSError) else f"{type(e).__name__}: {e}")


def start_background():
    def loop():
        while True:
            check()
            time.sleep(CHECK_EVERY)
    threading.Thread(target=loop, daemon=True).start()


def _clean_env():
    """The environment for the update script. A one-file exe passes its temp-folder settings down to anything it
    starts; the relaunched IMPort would reuse that folder, which is deleted when this copy exits ("Failed to load
    Python DLL"). So drop those settings and tell PyInstaller to start fresh."""
    env = {k: v for k, v in os.environ.items() if not k.startswith("_PYI") and k != "_MEIPASS2"}
    env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
    return env


def _script(body):
    bat = os.path.join(update_dir(), "import_update.bat")
    with open(bat, "w", encoding="utf-8") as f:
        f.write("@echo off\n" + body + '(goto) 2>nul & del "%~f0"\n')
    return bat


def _swap_script(exe, new):
    """A batch file that waits for this process to exit, swaps the files, and relaunches."""
    return _script(f'''set n=0
:retry
ping 127.0.0.1 -n 2 >nul
move /y "{new}" "{exe}" >nul 2>&1
if errorlevel 1 (
  set /a n+=1
  if %n% lss 30 goto retry
  exit /b 1
)
start "" "{exe}"
''')


def _setup_script(setup, exe, sha=""):
    """A batch file that ends every running copy of IMPort, runs the downloaded installer quietly, waits for it, and
    starts IMPort again. A copy left running (even one with no window) makes the installer give up, so it is ended
    here first, with retries. No /T: this script is itself a child of IMPort, and killing the whole tree killed it too,
    so the installer never ran and IMPort never came back. If a copy can't be ended or the installer fails, the reason goes into FAILED for the next
    start to show, and the details into IMPort-update.log and IMPort-setup.log in the temp folder."""
    name = os.path.basename(exe)
    return _script(rf"""set "LOG=%TEMP%\IMPort-update.log"
set "FAIL=%TEMP%\IMPort-update-failed.txt"
del "%FAIL%" 2>nul
for %%I in ("%TEMP%") do set "TMPS=%%~sI"
echo %date% %time% updating > "%LOG%"
ping 127.0.0.1 -n 3 >nul
set n=0
:kill
"%SystemRoot%\System32\taskkill.exe" /F /IM "{name}" >> "%LOG%" 2>&1
ping 127.0.0.1 -n 3 >nul
"%SystemRoot%\System32\tasklist.exe" /FI "IMAGENAME eq {name}" 2>nul | "%SystemRoot%\System32\find.exe" /I "{name}" >nul
if errorlevel 1 goto install
set /a n+=1
if %n% lss 3 goto kill
echo a copy of {name} could not be ended, running the installer anyway >> "%LOG%"
:install
set "HASH="
for /f "skip=1 delims=" %%A in ('%SystemRoot%\System32\certutil.exe -hashfile "{setup}" SHA256') do if not defined HASH set "HASH=%%A"
set "HASH=%HASH: =%"
if /i not "%HASH%"=="{sha}" (
  echo the installer changed after it was checked: not running it >> "%LOG%"
  echo The downloaded installer did not match its checksum and was not run. Try the update again.> "%FAIL%"
  goto relaunch
)
start /wait "" "{setup}" /VERYSILENT /SUPPRESSMSGBOXES /NORESTART /FORCECLOSEAPPLICATIONS /LOG=%TMPS%\IMPort-setup.log
if errorlevel 1 echo The installer could not finish. If IMPort will not close, restart the PC once and update again. Details: IMPort-setup.log in the temp folder.> "%FAIL%"
:relaunch
start "" "{exe}"
del "{setup}"
""")


def apply(exit_fn=lambda: os._exit(0)):
    """Download, verify and install the update, then restart. Returns an error string, or None on success."""
    with _lock:
        if STATE["busy"]:
            return "An update is already running."
        if not STATE["available"]:
            return "No update is available."
        STATE["busy"] = True
        url, want = STATE["url"], STATE["sha256"]
    log.info("update: downloading version %s", STATE["version"])
    try:
        if not getattr(sys, "frozen", False):
            return "Updates only apply to the installed IMPort, not when running from source."
        if not (url or "").startswith(ALLOWED):
            return "The update is not at an address IMPort trusts, so it was not installed."
        exe = sys.executable
        via_setup = installed()
        new = SETUP_TMP if via_setup else exe + ".new"
        h = hashlib.sha256()
        with _get(url) as r, open(new, "wb") as out:
            host = (urllib.parse.urlparse(r.geturl()).hostname or "").lower()
            if not any(host == h or host.endswith("." + h) for h in ALLOWED_HOSTS):
                out.close()
                os.remove(new)
                return "The download was sent somewhere IMPort does not trust, so it was discarded."
            while chunk := r.read(1 << 20):
                h.update(chunk)
                out.write(chunk)
        if h.hexdigest().lower() != want.lower():
            os.remove(new)
            return "The download didn't match its checksum, so it was discarded."
        bat = _setup_script(new, exe, want.lower()) if via_setup else _swap_script(exe, new)
        subprocess.Popen(["cmd", "/c", bat], creationflags=0x08000000, close_fds=True, env=_clean_env())  # no window
        log.info("update: downloaded and checked, the update script is running, IMPort will close and reopen")
        threading.Timer(0.5, exit_fn).start()  # let the HTTP reply go out first
        return None
    except OSError as e:
        log.warning("update failed: %s", e)
        return f"Couldn't update: {e}"
    finally:
        with _lock:
            STATE["busy"] = False
