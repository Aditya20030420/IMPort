"""IMPort (by IMPCE), browser UI. Runs on this PC only; drawings never leave the machine.

    python app.py        (or double-click Tally.bat) -> opens http://127.0.0.1:5005
"""
import glob, logging, os, shutil, subprocess, sys, tempfile, threading, uuid, webbrowser

import flask.cli
from flask import Flask, abort, jsonify, request, send_from_directory
from werkzeug.utils import secure_filename

import tally
import updater

HERE = os.path.dirname(os.path.abspath(__file__))
PORT = int(os.environ.get("PORT", 5005))  # the exe uses 5005; the dev preview may assign another
TAR = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32", "tar.exe")  # Windows 10+ bsdtar: zip, rar, 7z
app = Flask(__name__, static_folder=None)
app.config["MAX_CONTENT_LENGTH"] = 1024 ** 3
JOBS = {}  # in-memory job table; a restart forgets jobs, and purge() then deletes their files
WINDOW = False  # True when running in IMPort's own window rather than a browser tab
ORIGINS = {f"http://127.0.0.1:{PORT}", f"http://localhost:{PORT}"}


def purge():
    """Delete the copies of client files left by earlier runs (all of them at startup, finished ones later)."""
    busy = {j["root"] for j in JOBS.values() if j["result"] is None and j["error"] is None}
    for job, j in list(JOBS.items()):
        if j["root"] not in busy:
            del JOBS[job]
    for d in glob.glob(os.path.join(tempfile.gettempdir(), "tally_*")):
        if d not in busy:
            shutil.rmtree(d, ignore_errors=True)


@app.before_request
def local_only():
    # Other websites open in the browser can reach 127.0.0.1 too: a wrong Host means DNS rebinding,
    # a foreign Origin means a cross-site POST. Only IMPort's own page gets through.
    if request.host not in {o.split("//")[1] for o in ORIGINS}:
        abort(403)
    if request.method != "GET" and request.headers.get("Origin") not in ORIGINS:
        abort(403)


@app.get("/")
def index():
    return send_from_directory(HERE, "ui.html")


@app.get("/fonts/<name>")
def font(name):
    return send_from_directory(os.path.join(HERE, "fonts"), name)


@app.post("/api/run")
def start():
    purge()  # a new run replaces the last one's files
    root = tempfile.mkdtemp(prefix="tally_")
    dwg = os.path.join(root, "drawings")
    os.makedirs(dwg)
    for f in request.files.getlist("drawings"):
        name = secure_filename(os.path.basename(f.filename or "")) or "drawing.pdf"
        path = os.path.join(dwg, name)
        f.save(path)
        if name.lower().endswith((".zip", ".rar", ".7z")):
            ok = subprocess.run([TAR if os.path.exists(TAR) else "tar", "-xf", path, "-C", dwg], capture_output=True)
            os.remove(path)
            if ok.returncode:
                shutil.rmtree(root, ignore_errors=True)
                return jsonify(error=f"Couldn't open {name}: {ok.stderr.decode(errors='replace').strip()}"), 400
    prev = request.files.get("previous")
    prev_path = None
    if prev and prev.filename:
        prev_path = os.path.join(root, "previous.xlsx")
        prev.save(prev_path)
    out = os.path.join(root, (secure_filename(request.form.get("name", "")) or "port_matrix") + ".xlsx")
    job = uuid.uuid4().hex[:12]
    JOBS[job] = dict(root=root, step=0, total=1, message="Starting", result=None, error=None)

    def work():
        j = JOBS[job]
        try:
            j["result"] = tally.run(dwg, out, prev_path, lambda i, n, m: j.update(step=i, total=n, message=m))
        except SystemExit as e:
            j["error"] = str(e)
        except Exception as e:  # shown to the user instead of a silent dead spinner
            j["error"] = f"{type(e).__name__}: {e}"

    threading.Thread(target=work, daemon=True).start()
    return jsonify(job=job)


@app.get("/api/job/<job>")
def status(job):
    j = JOBS.get(job) or abort(404)
    r = j["result"]
    return jsonify(step=j["step"], total=j["total"], message=j["message"], error=j["error"], done=r is not None,
                   result=r and dict(r, out=os.path.basename(r["out"]), pdf=os.path.basename(r["pdf"]),
                                     review_xlsx=os.path.basename(r["review_xlsx"])))


@app.get("/api/file/<job>/<name>")
def file(job, name):
    j = JOBS.get(job) or abort(404)
    if name != secure_filename(name) or not name.endswith((".xlsx", ".pdf")):
        abort(404)
    return send_from_directory(j["root"], name, as_attachment=request.args.get("download") == "1")


@app.post("/api/open/<job>/<name>")
def open_file(job, name):
    """Open a result in the PC's own PDF/Excel app (a window has no 'new tab' to open it in)."""
    j = JOBS.get(job) or abort(404)
    if name != secure_filename(name) or not name.endswith((".xlsx", ".pdf")):
        abort(404)
    path = os.path.join(j["root"], name)
    os.path.exists(path) or abort(404)
    os.startfile(path)
    return jsonify(ok=True)


@app.get("/api/update")
def update_state():
    s = updater.STATE
    return jsonify(current=updater.VERSION, latest=s["version"], available=s["available"], error=s["error"], window=WINDOW)


@app.post("/api/update/apply")
def update_apply():
    err = updater.apply()
    return (jsonify(error=err), 500) if err else jsonify(ok=True)


def free_port(preferred):
    """The preferred port if nothing is using it, otherwise any free one."""
    import socket
    for p in (preferred, 0):
        s = socket.socket()
        try:
            s.bind(("127.0.0.1", p))
            return s.getsockname()[1]
        except OSError:
            pass
        finally:
            s.close()


def run_window():
    """IMPort in its own window (what the exe does): no terminal, no browser tab. Closing the window quits."""
    global WINDOW
    import ctypes, socket, time, webview
    WINDOW = True
    k32, u32 = ctypes.windll.kernel32, ctypes.windll.user32
    guard = k32.CreateMutexW(None, False, "IMPort-single-instance")  # noqa: F841  held until the process ends
    if k32.GetLastError() == 183:  # already running: bring that window to the front instead of opening another
        hwnd = 0
        for _ in range(80):  # the other copy may still be starting; give it 8 s to show its window
            hwnd = u32.FindWindowW(None, "IMPort")
            if hwnd:
                break
            time.sleep(.1)
        if hwnd:
            u32.ShowWindow(hwnd, 9)
            u32.SetForegroundWindow(hwnd)
            return
        if not getattr(sys, "frozen", False):
            return
        # The other copy never showed a window: a leftover from a crashed or half-closed run. Left alone it would
        # make every launch do nothing, and it locks the program's files so an update or uninstall can't finish.
        # End it (not this process, nor the launcher that started it) and carry on starting normally.
        import subprocess
        subprocess.run(["taskkill", "/F", "/T", "/IM", "IMPort.exe", "/FI", f"PID ne {os.getpid()}", "/FI", f"PID ne {os.getppid()}"],
                       capture_output=True, creationflags=0x08000000)
        time.sleep(1)
    port = free_port(PORT)
    ORIGINS.clear()
    ORIGINS.update({f"http://127.0.0.1:{port}", f"http://localhost:{port}"})
    purge()
    if getattr(sys, "frozen", False) or os.environ.get("IMPORT_UPDATE_API"):
        updater.start_background()
    logging.getLogger("werkzeug").setLevel(logging.ERROR)
    flask.cli.show_server_banner = lambda *a, **k: None
    threading.Thread(target=lambda: app.run(host="127.0.0.1", port=port, threaded=True), daemon=True).start()
    for _ in range(100):  # wait (up to 10 s) for the server before the window asks for the page
        if socket.socket().connect_ex(("127.0.0.1", port)) == 0:
            break
        time.sleep(.1)
    webview.settings["ALLOW_DOWNLOADS"] = True  # the result files are saved through a normal Save dialog
    webview.create_window("IMPort", f"http://127.0.0.1:{port}", width=1280, height=860, min_size=(900, 600))
    # A fixed profile folder, so the page keeps its light/dark choice (and no temp profile is left behind each run).
    profile = os.path.join(os.environ.get("LOCALAPPDATA") or tempfile.gettempdir(), "IMPort", "webview")
    webview.start(private_mode=False, storage_path=profile)
    purge()  # the client files copied for this run
    os._exit(0)


if __name__ == "__main__":
    if (getattr(sys, "frozen", False) or "--window" in sys.argv) and "--browser" not in sys.argv:
        run_window()
        sys.exit()
    import socket
    url = f"http://127.0.0.1:{PORT}"
    if socket.socket().connect_ex(("127.0.0.1", PORT)) == 0:  # already running: just open it
        webbrowser.open(url)
        sys.exit()
    purge()
    if getattr(sys, "frozen", False) or os.environ.get("IMPORT_UPDATE_API"):  # not on every dev run
        updater.start_background()
    if "--no-browser" not in sys.argv:
        threading.Timer(1, lambda: webbrowser.open(url)).start()
    print(f"IMPort is running at {url}\nKeep this window open while you use it; close it to stop.", flush=True)
    logging.getLogger("werkzeug").setLevel(logging.ERROR)  # no line per request (the page polls every second)
    flask.cli.show_server_banner = lambda *a, **k: None  # the two lines above say all the user needs
    app.run(host="127.0.0.1", port=PORT, threaded=True)
