"""IMPort (by IMPCE), browser UI. Runs on this PC only; drawings never leave the machine.

    python app.py        (or double-click Tally.bat) -> opens http://127.0.0.1:5005
"""
import glob, logging, os, re, secrets, shutil, subprocess, sys, tempfile, threading, uuid, webbrowser

import flask.cli
from flask import Flask, Response, abort, jsonify, request, send_from_directory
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
MAX_FILES = 400                  # most files one archive may hold
MAX_UNPACKED = 3 * 1024 ** 3     # most an archive may unpack to (a zip bomb is a few KB that unpack to terabytes)
MAX_PDF = 400 * 1024 ** 2        # biggest single drawing
MAX_XLSX = 60 * 1024 ** 2        # biggest current-matrix file
LOGDIR = os.path.join(os.environ.get("LOCALAPPDATA") or tempfile.gettempdir(), "IMPort", "logs")
LOGFILE = os.path.join(LOGDIR, "import.log")
log = logging.getLogger("import")


def setup_log():
    """A log file for tracing problems: when IMPort starts and closes, each run, every error with its details, and update steps.
    It stays on this PC (the Help window opens its folder). 1 MB at most per file, the last 4 files kept."""
    if log.handlers:
        return
    try:
        os.makedirs(LOGDIR, exist_ok=True)
        from logging.handlers import RotatingFileHandler
        h = RotatingFileHandler(LOGFILE, maxBytes=1_000_000, backupCount=3, encoding="utf-8")
    except OSError:
        return  # no log is better than no IMPort
    class OneLine(logging.Formatter):
        def format(self, r):
            r.args = tuple(re.sub(r"[\r\n]+", " ", x) if isinstance(x, str) else x for x in r.args) if isinstance(r.args, tuple) else r.args
            return super().format(r)
    h.setFormatter(OneLine("%(asctime)s %(levelname)s %(message)s"))
    log.addHandler(h)
    log.setLevel(logging.INFO)
    sys.excepthook = lambda t, v, tb: log.error("crash", exc_info=(t, v, tb))
    threading.excepthook = lambda x: log.error("a background task crashed", exc_info=(x.exc_type, x.exc_value, x.exc_traceback))
    log.info("IMPort %s starting (%s, Python %s)", updater.VERSION, "installed program" if getattr(sys, "frozen", False) else "from source",
             sys.version.split()[0])


def purge():
    """Delete the copies of client files left by earlier runs (all of them at startup, finished ones later)."""
    busy = {j["root"] for j in JOBS.values() if j["result"] is None and j["error"] is None}
    for job, j in list(JOBS.items()):
        if j["root"] not in busy:
            del JOBS[job]
    for d in glob.glob(os.path.join(tempfile.gettempdir(), "tally_*")):
        if d not in busy:
            shutil.rmtree(d, ignore_errors=True)


def is_link(path):
    """A symbolic link or a Windows junction: something that points somewhere else."""
    try:
        return os.path.islink(path) or bool(getattr(os.lstat(path), "st_file_attributes", 0) & 0x400)
    except OSError:
        return True


def tidy(dest):
    """After unpacking: keep only real PDFs that sit inside dest. Links, other file types and files that aren't PDFs are removed,
    and the total size is checked again."""
    root, total = os.path.realpath(dest), 0
    for base, dirs, files in os.walk(dest):
        for d in list(dirs):
            if is_link(os.path.join(base, d)):
                dirs.remove(d)
                try:
                    os.rmdir(os.path.join(base, d))
                except OSError:
                    pass
        for f in files:
            p = os.path.join(base, f)
            ok = (not is_link(p) and os.path.realpath(p).startswith(root + os.sep) and f.lower().endswith(".pdf")
                  and os.path.getsize(p) <= MAX_PDF)
            if ok:
                with open(p, "rb") as fh:
                    ok = fh.read(5) == b"%PDF-"
            if not ok:
                try:
                    os.remove(p)
                except OSError:
                    pass
                continue
            total += os.path.getsize(p)
            if total > MAX_UNPACKED:
                raise ValueError("it unpacks to more than 3 GB")


def unpack(path, dest):
    """Open a zip/rar/7z archive carefully: read its list first (file count and size limits), unpack with a time limit, then
    tidy. Raises ValueError with a plain reason."""
    tar = TAR if os.path.exists(TAR) else "tar"
    try:
        ls = subprocess.run([tar, "-tvf", path], capture_output=True, timeout=120, creationflags=0x08000000)
        if ls.returncode:
            raise ValueError(ls.stderr.decode(errors="replace").strip() or "it isn't a readable archive")
        lines = ls.stdout.decode(errors="replace").splitlines()
        if len(lines) > MAX_FILES:
            raise ValueError(f"it holds {len(lines)} files and the limit is {MAX_FILES}")
        total = sum(int(f[4]) for f in (l.split(None, 8) for l in lines) if len(f) > 4 and f[4].isdigit())
        if total > MAX_UNPACKED:
            raise ValueError("it would unpack to more than 3 GB")
        ok = subprocess.run([tar, "-xf", path, "-C", dest], capture_output=True, timeout=600, creationflags=0x08000000)
    except subprocess.TimeoutExpired:
        raise ValueError("it took too long to open")
    if ok.returncode:
        raise ValueError(ok.stderr.decode(errors="replace").strip() or "it couldn't be unpacked")
    tidy(dest)


@app.errorhandler(Exception)
def failed(e):
    from werkzeug.exceptions import HTTPException
    if isinstance(e, HTTPException):
        return e
    log.exception("a request failed: %s %s", request.method, request.path)
    return jsonify(error=f"{type(e).__name__}: {e}"), 500


@app.get("/api/log")
def log_info():
    """Where the log is and its last lines, for the Help window."""
    try:
        with open(LOGFILE, encoding="utf-8", errors="replace") as f:
            tail = f.read()[-6000:].splitlines()[-40:]
    except OSError:
        tail = []
    return jsonify(path=LOGFILE, lines=tail)


@app.post("/api/log/open")
def log_open():
    os.path.isdir(LOGDIR) or abort(404)
    os.startfile(LOGDIR)
    return jsonify(ok=True)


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
    """The page, with a content-security policy: only this page's own script and styles run, nothing from outside is loaded,
    it can't be shown inside another site, and nothing can be submitted away from IMPort."""
    nonce = secrets.token_urlsafe(16)
    with open(os.path.join(HERE, "ui.html"), encoding="utf-8") as f:
        html = re.sub(r"<(script|style)\b(?![^>]*\bnonce=)", rf'<\1 nonce="{nonce}"', f.read())
    resp = Response(html, mimetype="text/html")
    resp.headers["Content-Security-Policy"] = "; ".join([
        "default-src 'none'", f"script-src 'nonce-{nonce}'", f"style-src 'nonce-{nonce}'", "style-src-attr 'unsafe-inline'",
        "img-src 'self' data: blob:", "font-src 'self'", "connect-src 'self'", "frame-src 'self'", "object-src 'none'",
        "base-uri 'none'", "form-action 'none'", "frame-ancestors 'self'"])
    return resp


@app.after_request
def protect(resp):
    resp.headers["X-Content-Type-Options"] = "nosniff"
    resp.headers["Referrer-Policy"] = "no-referrer"
    resp.headers["Cross-Origin-Resource-Policy"] = "same-origin"
    resp.headers["X-Frame-Options"] = "SAMEORIGIN"
    if request.path.startswith("/api/") and not request.path.startswith("/api/file/"):
        resp.headers["Cache-Control"] = "no-store"  # answers about a run are never kept
    return resp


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
        stem, ext, k = os.path.splitext(name)[0], os.path.splitext(name)[1], 2
        while os.path.exists(path):  # two files with the same name no longer overwrite each other
            path = os.path.join(dwg, f"{stem} ({k}){ext}")
            k += 1
        f.save(path)
        try:
            if name.lower().endswith((".zip", ".rar", ".7z")):
                unpack(path, dwg)
                os.remove(path)
            elif not name.lower().endswith(".pdf"):
                raise ValueError("it isn't a PDF or an archive (.zip .rar .7z)")
            else:
                if os.path.getsize(path) > MAX_PDF:
                    raise ValueError("it is larger than 400 MB")
                with open(path, "rb") as fh:
                    if fh.read(5) != b"%PDF-":
                        raise ValueError("it doesn't contain a PDF (the file may be damaged or renamed)")
        except ValueError as e:
            shutil.rmtree(root, ignore_errors=True)
            log.warning("a file was refused: %s (%s)", name, e)
            return jsonify(error=f"Couldn't use {name}: {e}"), 400
    prev = request.files.get("previous")
    prev_path = None
    if prev and prev.filename:
        prev_path = os.path.join(root, "previous.xlsx")
        prev.save(prev_path)
        with open(prev_path, "rb") as fh:
            head = fh.read(4)
        if head[:2] != b"PK" or os.path.getsize(prev_path) > MAX_XLSX:  # an .xlsx is a zip; refuse anything else or oversized
            shutil.rmtree(root, ignore_errors=True)
            return jsonify(error="The current matrix isn't a normal .xlsx file (or it is larger than 60 MB)."), 400
    out = os.path.join(root, (secure_filename(request.form.get("name", "")) or "port_matrix") + ".xlsx")
    job = uuid.uuid4().hex  # long, so it can't be guessed
    JOBS[job] = dict(root=root, step=0, total=1, message="Starting", result=None, error=None)

    log.info("run %s: %d drawing file(s)%s", job, len(glob.glob(os.path.join(dwg, "**", "*"), recursive=True)),
             ", with a current matrix" if prev_path else "")

    def work():
        j = JOBS[job]
        try:
            drawings, errors, _ = tally.analyse(dwg, prev_path, lambda i, n, m: j.update(step=i, total=n, message=m))
            j.update(drawings=drawings, errors=errors, out=out, prev=prev_path, stage="check", pages={})
            log.info("run %s: %d drawing(s) read, waiting for the check%s", job, len(drawings), f", {len(errors)} skipped" if errors else "")
        except SystemExit as e:
            j["error"] = str(e)
            log.warning("run %s stopped: %s", job, e)
        except Exception as e:  # shown to the user instead of a silent dead spinner
            j["error"] = f"{type(e).__name__}: {e}"
            log.exception("run %s failed while reading", job)

    threading.Thread(target=work, daemon=True).start()
    return jsonify(job=job)


def room_table(d):
    return {n: dict(c) for n, c in d["rooms"].items() if not n.startswith("GUEST ROOM NO.")}


def room_names(d):
    """Rooms a symbol can be moved to: the drawing's own room names, the ones found, and COMMON AREA."""
    return sorted({l[0] for l in d["ctx"]["labels"]} | set(room_table(d)) | {"COMMON AREA"})


def check_view(drawings):
    """What the check screen needs: every counted symbol and every unexplained mark, in sheet coordinates."""
    out = []
    for i, d in enumerate(drawings):
        n = len(d["syms"])
        pts = [dict(id=k, item=s.item, x=round(s.x, 1), y=round(s.y, 1), room=d["place"].get(tally.skey(s), ""),
                    conf=d["conf"].get(tally.skey(s), ("", None))[0], alt=d["conf"].get(tally.skey(s), ("", None))[1]) for k, s in enumerate(d["syms"])]
        pts += [dict(id=n + k, item=tally.BATH, x=round(s.x, 1), y=round(s.y, 1)) for k, s in enumerate(d["bsyms"])]
        out.append(dict(i=i, file=os.path.basename(d["path"]), floors=[tally.floor_name(k) for k in d["keys"]], w=d["size"][0],
                        h=d["size"][1], syms=pts, lost=[[round(x, 1), round(y, 1)] for x, y in d["lost"]],
                        items=dict(d["items"], **({tally.BATH: d["bath"]} if d["bath"] else {})), flags=d["flags"],
                        rooms=room_table(d), names=room_names(d)))
    return out


@app.get("/api/job/<job>")
def status(job):
    j = JOBS.get(job) or abort(404)
    r = j["result"]
    return jsonify(step=j["step"], total=j["total"], message=j["message"], error=j["error"], done=r is not None,
                   check=check_view(j["drawings"]) if j.get("stage") == "check" else None,
                   items=list(tally.ITEMS) + [tally.BATH],
                   result=r and dict(r, out=os.path.basename(r["out"]), pdf=os.path.basename(r["pdf"]),
                                     review_xlsx=os.path.basename(r["review_xlsx"])))


@app.post("/api/job/<job>/recount")
def recount_one(job):
    """Counts, rooms and the room of every symbol for one drawing with the user's changes so far (nothing is stored)."""
    j = JOBS.get(job) or abort(404)
    j.get("stage") == "check" or abort(409)
    body = request.get_json(silent=True) or {}
    i = int(body.get("i", -1))
    0 <= i < len(j["drawings"]) or abort(404)
    d, e = j["drawings"][i], body.get("edit", {})
    r = tally.recount(d, e.get("remove", []), [tuple(a) for a in e.get("add", [])], [], e.get("move", {}))
    n = len(d["syms"])
    adds = [a for a in e.get("add", []) if a[0] in tally.ITEMS]
    placed = [r["place"].get(tally.skey(tally.Sym("", a[0], float(a[1]), float(a[2]), 0)), "") for a in adds]
    cf = {k: list(r["conf"].get(tally.skey(s), ("", None))) for k, s in enumerate(d["syms"])}
    return jsonify(orig={k: r["place"].get(tally.skey(s), "") for k, s in enumerate(d["syms"])}, added=placed, conf=cf,
                   rooms=room_table(r), names=room_names(r), items=dict(r["items"], **({tally.BATH: r["bath"]} if r["bath"] else {})))


@app.post("/api/job/<job>/reopen")
def reopen(job):
    """Back from the results to the check screen: the drawings are still held, so the counts can be changed and built again."""
    j = JOBS.get(job) or abort(404)
    j.get("drawings") or abort(409)
    j.update(stage="check", result=None, error=None)
    return jsonify(check=check_view(j["drawings"]), items=list(tally.ITEMS) + [tally.BATH])


@app.get("/api/job/<job>/page/<int:i>.png")
def page_image(job, i):
    """The drawing as a picture for the check screen, drawn on first request, in the sheet's own orientation."""
    import fitz
    j = JOBS.get(job) or abort(404)
    ds = j.get("drawings") or abort(404)
    i < len(ds) or abort(404)
    if i not in j["pages"]:
        page = fitz.open(ds[i]["path"])[0]
        j["pages"][i] = page.get_pixmap(matrix=fitz.Matrix(1, 1), alpha=False).tobytes("png")
    return Response(j["pages"][i], mimetype="image/png")


@app.post("/api/job/<job>/confirm")
def confirm(job):
    """{edits: {"<drawing>": {remove: [ids], add: [[item, x, y]], ignored: [[x, y]]}}}: apply them, then write the files.
    A drawing with an unexplained mark can't be signed off until every one was added as a symbol or marked as not one."""
    j = JOBS.get(job) or abort(404)
    j.get("stage") == "check" or abort(409)
    edits = (request.get_json(silent=True) or {}).get("edits", {})
    done, bad = [], []
    for i, d in enumerate(j["drawings"]):
        e = edits.get(str(i), {})
        add = [(str(a[0]), float(a[1]), float(a[2]), (a[3] if len(a) > 3 else None)) for a in e.get("add", [])]
        ign = [(float(x), float(y)) for x, y in e.get("ignored", [])]
        left = [m for m in d["lost"] if not any(abs(m[0] - x) < 1 and abs(m[1] - y) < 1 for x, y in ign)
                and not any(abs(m[0] - a[1]) <= 30 and abs(m[1] - a[2]) <= 30 for a in add)]
        if left:
            bad.append(f"{os.path.basename(d['path'])}: {len(left)} unexplained mark{'s' if len(left) > 1 else ''} still to look at")
            continue
        mv = e.get("move", {})
        done.append(tally.recount(d, e.get("remove", []), add, ign, mv) if (e.get("remove") or add or ign or mv) else d)
    if bad:
        return jsonify(error="Not signed off yet. " + "; ".join(bad)), 400
    j["stage"] = "write"

    log.info("run %s: confirmed, %d hand change(s)", job, sum(len(d.get("changes", ())) for d in done))

    def work():
        try:
            j["result"] = tally.finish(done, j["errors"], j["out"], j["prev"], lambda i, n, m: j.update(step=i, total=n, message=m), len(done))
            log.info("run %s: the Excel is written (%s)", job, os.path.basename(j["out"]))
        except SystemExit as ex:
            j["error"] = str(ex)
            log.warning("run %s stopped while writing: %s", job, ex)
        except Exception as ex:
            j["error"] = f"{type(ex).__name__}: {ex}"
            log.exception("run %s failed while writing", job)

    threading.Thread(target=work, daemon=True).start()
    return jsonify(ok=True)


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
    return jsonify(current=updater.VERSION, latest=s["version"], available=s["available"], error=s["error"], failed=s["failed"], window=WINDOW)


@app.post("/api/update/check")
def update_check():
    """The help window's 'Check for updates': look now instead of waiting for the next minute."""
    updater.check()
    return update_state()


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


def leftover_pids(tasklist_csv, me, parent):
    """PIDs of every IMPort.exe in `tasklist /FO CSV /NH` output except this process and the launcher that started it."""
    out = []
    for line in tasklist_csv.splitlines():
        cols = [c.strip('"') for c in line.split('","')]
        if len(cols) > 1 and cols[0].lower() == "import.exe" and cols[1].isdigit() and int(cols[1]) not in (me, parent):
            out.append(int(cols[1]))
    return out


def end_leftovers():
    """This copy holds the single-instance lock, so any other IMPort.exe is a leftover of an earlier run (a hidden one that
    survived its window closing). Left alone it makes the installer refuse to update, so end it."""
    import subprocess
    try:
        out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq IMPort.exe", "/FO", "CSV", "/NH"], capture_output=True, text=True,
                             creationflags=0x08000000, timeout=15).stdout
        for pid in leftover_pids(out, os.getpid(), os.getppid()):
            subprocess.run(["taskkill", "/F", "/PID", str(pid)], capture_output=True, creationflags=0x08000000, timeout=15)
    except Exception:  # never stop IMPort from opening over this
        pass


def quit_now():
    """Leave for good: the window is gone, so end every thread of this process at once. Waiting for webview.start() to
    return is what left hidden copies running."""
    try:
        log.info("window closed, IMPort is leaving")
        tally.stop_workers()
        purge()  # the client files copied for this run
    finally:
        os._exit(0)


def run_window():
    """IMPort in its own window (what the exe does): no terminal, no browser tab. Closing the window quits."""
    global WINDOW
    setup_log()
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
    if getattr(sys, "frozen", False):
        end_leftovers()
    port = free_port(PORT)
    ORIGINS.clear()
    ORIGINS.update({f"http://127.0.0.1:{port}", f"http://localhost:{port}"})
    purge()
    if getattr(sys, "frozen", False) or os.environ.get("IMPORT_UPDATE_API"):
        updater.start_background()
    logging.getLogger("werkzeug").setLevel(logging.ERROR)
    flask.cli.show_server_banner = lambda *a, **k: None
    threading.Thread(target=lambda: app.run(host="127.0.0.1", port=port, threaded=True), daemon=True).start()
    threading.Thread(target=tally.preload, daemon=True).start()  # the slow libraries load while the window opens
    for _ in range(100):  # wait (up to 10 s) for the server before the window asks for the page
        if socket.socket().connect_ex(("127.0.0.1", port)) == 0:
            break
        time.sleep(.1)
    webview.settings["ALLOW_DOWNLOADS"] = True  # the result files are saved through a normal Save dialog
    win = webview.create_window("IMPort", f"http://127.0.0.1:{port}", width=1280, height=860, min_size=(900, 600))
    win.events.closed += quit_now  # the moment the window closes, the whole program ends

    def watchdog():  # if the window is gone but the program somehow isn't, end it
        seen, gone = False, 0
        while True:
            time.sleep(2)
            h, pid = u32.FindWindowW(None, "IMPort"), ctypes.c_ulong(0)
            if h:
                u32.GetWindowThreadProcessId(h, ctypes.byref(pid))
            if h and pid.value == os.getpid():
                seen, gone = True, 0
            elif seen:
                gone += 1
                if gone >= 5:
                    quit_now()
    threading.Thread(target=watchdog, daemon=True).start()
    # A fixed profile folder, so the page keeps its light/dark choice (and no temp profile is left behind each run).
    profile = os.path.join(os.environ.get("LOCALAPPDATA") or tempfile.gettempdir(), "IMPort", "webview")
    webview.start(private_mode=False, storage_path=profile)
    quit_now()


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "--read-one":  # a reader process started by IMPort itself: read one drawing, no window
        sys.exit(tally.worker_main(sys.argv[2:]))
    if (getattr(sys, "frozen", False) or "--window" in sys.argv) and "--browser" not in sys.argv:
        run_window()
        sys.exit()
    import socket
    url = f"http://127.0.0.1:{PORT}"
    if socket.socket().connect_ex(("127.0.0.1", PORT)) == 0:  # already running: just open it
        webbrowser.open(url)
        sys.exit()
    setup_log()
    purge()
    if getattr(sys, "frozen", False) or os.environ.get("IMPORT_UPDATE_API"):  # not on every dev run
        updater.start_background()
    if "--no-browser" not in sys.argv:
        threading.Timer(1, lambda: webbrowser.open(url)).start()
    print(f"IMPort is running at {url}\nKeep this window open while you use it; close it to stop.", flush=True)
    logging.getLogger("werkzeug").setLevel(logging.ERROR)  # no line per request (the page polls every second)
    flask.cli.show_server_banner = lambda *a, **k: None  # the two lines above say all the user needs
    threading.Thread(target=tally.preload, daemon=True).start()
    app.run(host="127.0.0.1", port=PORT, threaded=True)
