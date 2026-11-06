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


@app.get("/api/update")
def update_state():
    s = updater.STATE
    return jsonify(current=updater.VERSION, latest=s["version"], available=s["available"], error=s["error"])


@app.post("/api/update/apply")
def update_apply():
    err = updater.apply()
    return (jsonify(error=err), 500) if err else jsonify(ok=True)


if __name__ == "__main__":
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
