"""Self-update for IMPort.exe, from the public releases repo.

The code repo is private, so releases live in a separate public one that holds only IMPort.exe.
Only the version check goes out over the internet; no drawing or matrix ever leaves the PC.
The download must match the SHA-256 GitHub records for the release file, or it is refused.
"""
import hashlib, json, os, re, subprocess, sys, tempfile, threading, time, urllib.request

VERSION = "1.4"
REPO = "Aditya20030420/IMPort-releases"
ASSET = "IMPort.exe"
CHECK_EVERY = 6 * 3600  # seconds; the app is often left open all day

# Tests may point these at a local server; a frozen exe never honours that.
API = "https://api.github.com/repos/%s/releases/latest" % REPO
if not getattr(sys, "frozen", False):
    API = os.environ.get("IMPORT_UPDATE_API", API)

STATE = {"available": False, "version": None, "url": None, "sha256": None, "error": None, "busy": False}
_lock = threading.Lock()


def parse(tag):
    """'v1.4' / '1.4.2' -> (1, 4, 2); None if it isn't a version."""
    m = re.fullmatch(r"v?(\d+(?:\.\d+)*)", (tag or "").strip())
    return tuple(int(x) for x in m.group(1).split(".")) if m else None


def _get(url):
    req = urllib.request.Request(url, headers={"User-Agent": "IMPort-updater", "Accept": "application/vnd.github+json"})
    return urllib.request.urlopen(req, timeout=15)


def check():
    """Ask the releases repo for the newest version and record it in STATE."""
    try:
        with _get(API) as r:
            rel = json.load(r)
        new, cur = parse(rel.get("tag_name")), parse(VERSION)
        asset = next((a for a in rel.get("assets", []) if a.get("name") == ASSET), None)
        digest = (asset or {}).get("digest") or ""
        with _lock:
            STATE.update(error=None, version=rel.get("tag_name", "").lstrip("v"))
            newer = bool(new and cur and new > cur and asset)
            # Without a published checksum we can't verify the file, so don't offer a blind swap.
            STATE.update(available=newer and digest.startswith("sha256:"),
                         url=asset and asset.get("browser_download_url"),
                         sha256=digest[7:] if digest.startswith("sha256:") else None)
            if newer and not digest.startswith("sha256:"):
                STATE["error"] = "A newer version exists but has no checksum; download it manually."
    except Exception as e:  # offline, rate-limited, repo missing: stay quiet, try again later
        with _lock:
            STATE.update(available=False, error=None if isinstance(e, OSError) else f"{type(e).__name__}: {e}")


def start_background():
    def loop():
        while True:
            check()
            time.sleep(CHECK_EVERY)
    threading.Thread(target=loop, daemon=True).start()


def _swap_script(exe, new):
    """A batch file that waits for this process to exit, swaps the files, and relaunches."""
    bat = os.path.join(tempfile.gettempdir(), "import_update.bat")
    with open(bat, "w", encoding="utf-8") as f:
        f.write(f'''@echo off
set n=0
:retry
ping 127.0.0.1 -n 2 >nul
move /y "{new}" "{exe}" >nul 2>&1
if errorlevel 1 (
  set /a n+=1
  if %n% lss 30 goto retry
  exit /b 1
)
start "" "{exe}"
(goto) 2>nul & del "%~f0"
''')
    return bat


def apply(exit_fn=lambda: os._exit(0)):
    """Download, verify and install the update, then restart. Returns an error string, or None on success."""
    with _lock:
        if STATE["busy"]:
            return "An update is already running."
        if not STATE["available"]:
            return "No update is available."
        STATE["busy"] = True
        url, want = STATE["url"], STATE["sha256"]
    try:
        if not getattr(sys, "frozen", False):
            return "Updates only apply to IMPort.exe, not when running from source."
        exe = sys.executable
        new = exe + ".new"
        h = hashlib.sha256()
        with _get(url) as r, open(new, "wb") as out:
            while chunk := r.read(1 << 20):
                h.update(chunk)
                out.write(chunk)
        if h.hexdigest().lower() != want.lower():
            os.remove(new)
            return "The download didn't match its checksum, so it was discarded."
        subprocess.Popen(["cmd", "/c", _swap_script(exe, new)], creationflags=0x08000000 | 0x00000008,  # no window, detached
                         close_fds=True)
        threading.Timer(0.5, exit_fn).start()  # let the HTTP reply go out first
        return None
    except OSError as e:
        return f"Couldn't update: {e}"
    finally:
        with _lock:
            STATE["busy"] = False
