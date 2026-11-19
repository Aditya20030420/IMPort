"""python test_tally.py  -- rule checks, plus an end-to-end run when the Ghaziabad reference set is available
(set TALLY_DRAWINGS to the PDF folder and TALLY_PREVIOUS to the V1.0 matrix)."""
import os, tempfile
import openpyxl
import tally

assert tally.floor_keys("6TH & 7TH GUEST FLOOR") == [6, 7]
assert tally.floor_keys("SECOUND  FLOOR") == [2] and tally.floor_keys("FOUTH FLOOR") == [4]
assert tally.floor_keys("BASEMENT 02") == [-2] and tally.floor_keys("SERVER ROOM (1st Floor)") == [100]
assert tally.floor_keys("BANQUET BLOCK FF ICT 31/07/2026") == [1] and tally.floor_keys("BANQUET_BLOCK_FF_ICT_LAYOUT.pdf") == [1]
assert tally.floor_keys("MAIN BLOCK GF ICT") == [0] and tally.floor_keys("BLOCK_SF_ICT") == [2] and tally.floor_keys("6TH_FLOOR_ICT") == [6]
assert tally.floor_keys("SERVICE FLOOR") == []  # paired with the leftover floor sheet instead

# a floor that the title and file name don't give is found from the sheet's own text, or by elimination
sp = lambda *ts: [(t, None, sz, 0) for t, sz in ts]
assert tally.floor_from_sheet(sp(("ICT NOTES", 6), ("SECOND FLOOR ICT LAYOUT", 20), ("REFER 5TH FLOOR", 5)), {}) == [2]
assert tally.floor_from_sheet(sp(("OPEN TERRACE FOR MEP SERVICES & EQUIPMENTS", 12), ("GREEN AREA AT BELOW LEVEL", 9)), {}) == []
assert tally.floor_from_sheet(sp(("LOBBY", 9), ("CAFE", 9), ("KITCHEN", 9)), {1: ["LOBBY", "CAFE", "KITCHEN", "BAR"], 2: ["GUEST ROOM 01"]}) == [1]
assert tally.floor_from_sheet(sp(("LOBBY", 9)), {1: ["LOBBY"]}) == []
fake = lambda keys: dict(path=f"x{keys}.pdf", keys=keys, flags=[])
ds, errs = tally.resolve_floors([fake([1]), fake([]), fake([])], {1: [], 2: [], 3: []}, lambda d, k: dict(d, keys=[k]))
assert [d["keys"] for d in ds] == [[1], [2], [3]] and not errs and "taken to be SECOND FLOOR" in ds[1]["flags"][0]
ds, errs = tally.resolve_floors([fake([1]), fake([])], {1: []}, lambda d, k: dict(d, keys=[k]))
assert len(ds) == 1 and len(errs) == 1

assert tally.switch_mix(49) == (1, 1) and tally.switch_mix(29) == (0, 1) and tally.switch_mix(14) == (1, 0)
assert tally.switch_mix(0) == (0, 0) and tally.switch_mix(96) == (0, 2)
assert tally.pick_rack(9) == "AM" and tally.pick_rack(22) == "AN" and tally.pick_rack(60) == "AP"

assert tally.score("GAURD ROOM", "GUARD ROOM") >= 0.88
assert tally.score("LIFT LOBBY", "GUEST LIFT LOBY") > tally.score("LIFT LOBBY", "SERVICE LIFT LOBBY") >= 0.88
assert tally.score("DIR. OF FINANCE", "DIRECTOR OF FINANCE") >= 0.88
assert tally.score("STAFF ENTRY", "STAFF PANTRY") < 0.88
assert tally.score("SERVICE COUNTER 01", "SERVICE COUNTER 02") == 0

# room notes become one check-list line per floor and kind, with a hint when a cleared room looks renamed
review = []
tally.room_review("THIRD FLOOR", [["FRONY DESK 01", {}, [("cleared", "", "FRONY DESK 01")]],
                                  ["BAR", {}, [("cleared", "", "BAR")]],
                                  ["FRONT DESK", {}, [("new", "", "FRONT DESK"), ("plates", "", "FRONT DESK")]],
                                  ["TRANING ROOM", {}, [("renamed", "", "TRANING ROOM = TRAINING ROOM")]]], review)
assert [r[1] for r in review] == ["Room", "New", "Plates", "Names"] and review[0][2] == "2 rooms", review
assert "Maybe renamed: FRONY DESK 01 -> FRONT DESK." in review[0][7] and "BAR ->" not in review[0][7], review[0][7]

# walls: an outlet goes to the room on its side of a wall, even when the next room's name is closer
walls = tally.Walls([{"layer": "BLOCK$0$I-(Hatch) Wall", "items": [("l", (50, 0), (50, 100))]},
                     {"layer": "I-Furniture", "items": [("l", (70, 0), (70, 100))]}], tally.fitz.Identity)
assert walls.crossed(10, 50, 90, 50) == 1 and walls.crossed(60, 50, 90, 50) == 0  # furniture isn't a wall
assert walls.crossed(52, 50, 10, 50) == 0  # the wall an outlet is mounted on doesn't count
lab = lambda n, x: (n, tally.fitz.Rect(x, 45, x + 10, 55), 9, True)
out = tally.Sym("D", "Data", 60, 50, 1)
assert list(tally.assign([out], [lab("A", 20), lab("B", 100)], False)[0]) == ["A"]  # nearest name, no walls
assert list(tally.assign([out], [lab("A", 20), lab("B", 100)], False, walls)[0]) == ["B"]

# a room written small counts when the current matrix has it; a name written twice is numbered when the matrix numbers it
R = tally.fitz.Rect
lines = [("LOBBY 20 SQM", R(0, 0, 60, 9), 9), ("MAITRE DE", R(200, 0, 230, 5), 5),
         ("FRONT DESK", R(400, 0, 440, 9), 9), ("FRONT DESK", R(500, 0, 540, 9), 9)]
assert "MAITRE DE" not in [l[0] for l in tally.room_labels(lines)]
names = sorted(l[0] for l in tally.room_labels(lines, ["MAITRE DE", "FRONY DESK 01", "FRONY DESK 02"]))
assert names == ["FRONT DESK 01", "FRONT DESK 02", "LOBBY", "MAITRE DE"], names

# shape matching: a scaled, turned copy is found even with its shading cut into different pieces;
# the same outlines without the shading, or a lone circle, are not
red, blue = ((1.0, 0.0, 0.0), None), ((0.0, 0.0, 1.0), (0.0, 0.0, 1.0))
tmpl = [(red, "cccc", 31.4, 0, 0), (red, "l", 10, 5, 0), (red, "l", 6, -4, 3)] + [(blue, "lll", 4, 0, 1)] * 4
turn = lambda x, y, at: (at[0] - 0.5 * y, at[1] + 0.5 * x)  # 90 degrees, half size
copy_ = lambda at, shade: [(k, t, L * 0.5, *turn(x, y, at)) for k, t, L, x, y in tmpl[:3]] + \
    ([(blue, "llllll", 4, *turn(0, 1, at)), (blue, "ll", 4, *turn(0, 1, at))] if shade else [])
plan = copy_((100, 100), True) + copy_((200, 200), False) + [(red, "cccc", 15.7, 300, 300)]
hits = tally.find_shape(tmpl, 6, tally.Pieces(plan), lambda x, y: False)
assert len(hits) == 1 and abs(hits[0][0] - 100) < 1 and abs(hits[0][1] - 100) < 1 and hits[0][2] == 0.5, hits

# drawings with no text say why instead of counting zero
d = tempfile.mkdtemp()
doc = tally.fitz.open(); p = doc.new_page()
p.insert_image(p.rect, keep_proportion=False, pixmap=tally.fitz.Pixmap(tally.fitz.csRGB, tally.fitz.IRect(0, 0, 60, 40), 0))
doc.save(os.path.join(d, "5TH FLOOR scan.pdf"))
doc = tally.fitz.open(); p = doc.new_page(); p.draw_line((10, 10), (500, 700)); doc.save(os.path.join(d, "6TH FLOOR lines.pdf"))
for f, why in [("5TH FLOOR scan.pdf", "scanned image"), ("6TH FLOOR lines.pdf", "no readable text")]:
    try:
        tally.read_drawing(os.path.join(d, f)); raise AssertionError(f)
    except ValueError as e:
        assert why in str(e), e
try:
    tally.run(d, os.path.join(d, "out.xlsx")); raise AssertionError("run should stop")
except SystemExit as e:
    assert "scanned image" in str(e) and "no readable text" in str(e), e

# the local server only answers its own page: no DNS rebinding, no cross-site POSTs
import app
c = app.app.test_client()
host = {"base_url": f"http://127.0.0.1:{app.PORT}"}
assert c.get("/", **host).status_code == 200 and c.get("/fonts/inter.woff2", **host).status_code == 200
assert c.get("/", base_url="http://evil.example").status_code == 403
assert c.post("/api/run", headers={"Origin": "https://evil.example"}, **host).status_code == 403
assert c.post("/api/run", **host).status_code == 403  # no Origin at all
old = tempfile.mkdtemp(prefix="tally_")
app.purge()
assert not os.path.exists(old)

# "open in your PDF app": only the job's own pdf/xlsx files, and only for IMPort's own page
root = tempfile.mkdtemp(prefix="tally_")
open(os.path.join(root, "r.pdf"), "wb").write(b"%PDF")
app.JOBS["j1"] = dict(root=root, step=0, total=1, message="", result=None, error=None)
opened = []
real_startfile, os.startfile = os.startfile, opened.append
okh = {**host, "headers": {"Origin": f"http://127.0.0.1:{app.PORT}"}}
assert c.post("/api/open/j1/r.pdf", **okh).status_code == 200 and opened == [os.path.join(root, "r.pdf")]
assert c.post("/api/open/j1/missing.pdf", **okh).status_code == 404
assert c.post("/api/open/j1/r.exe", **okh).status_code == 404           # only pdf / xlsx
assert c.post("/api/open/nojob/r.pdf", **okh).status_code == 404
assert c.post("/api/open/j1/r.pdf", headers={"Origin": "https://evil.example"}, **host).status_code == 403
os.startfile = real_startfile
app.purge()

# self-update: version order, the checksum rule, and the swap script
import http.server, json, subprocess, threading, time
import updater
assert updater.parse("v1.10") > updater.parse("1.9") and updater.parse("junk") is None
REL = {}
NEW_EXE = b"echo new> ran.txt\r\nexit\r\n"  # stands in for the downloaded IMPort.exe
NEW_SETUP = b""                              # ...and for the downloaded installer (set per test)
class Fake(http.server.BaseHTTPRequestHandler):
    def do_GET(self):
        self.send_response(200); self.end_headers()
        self.wfile.write({"/asset": NEW_EXE, "/setup": NEW_SETUP}.get(self.path) or json.dumps(REL).encode())
    def log_message(self, *a): pass
srv = http.server.HTTPServer(("127.0.0.1", 0), Fake)
threading.Thread(target=srv.serve_forever, daemon=True).start()
updater.API = f"http://127.0.0.1:{srv.server_port}/"
updater.ALLOWED, updater.ALLOWED_HOSTS = ("http://127.0.0.1",), ("127.0.0.1",)   # the real addresses are only https://github.com
asset = lambda digest=None: {"name": "IMPort.exe", "browser_download_url": "http://x/IMPort.exe", **({"digest": digest} if digest else {})}
REL = {"tag_name": "v99.0", "assets": [asset("sha256:ab")]}
updater.check(); assert updater.STATE["available"] and updater.STATE["version"] == "99.0", updater.STATE
REL = {"tag_name": "v99.0", "assets": [asset()]}                   # no checksum: not offered, user told why
updater.check(); assert not updater.STATE["available"] and updater.STATE["error"], updater.STATE
REL = {"tag_name": "v" + updater.VERSION, "assets": [asset("sha256:ab")]}  # already current
updater.check(); assert not updater.STATE["available"]
REL = {"tag_name": "v99.0", "assets": []}                          # release without the exe
updater.check(); assert not updater.STATE["available"]
# an installed copy asks for the installer, a loose exe for the single file
two = {"tag_name": "v99.0", "assets": [asset("sha256:ab"), {"name": "IMPort-Setup.exe", "browser_download_url": "http://x/Setup", "digest": "sha256:cd"}]}
REL = two
real_installed = updater.installed
updater.installed = lambda: True
updater.check(); assert updater.STATE["url"] == "http://x/Setup" and updater.STATE["sha256"] == "cd", updater.STATE
updater.installed = lambda: False
updater.check(); assert updater.STATE["url"] == "http://x/IMPort.exe" and updater.STATE["sha256"] == "ab", updater.STATE
updater.installed = real_installed
updater.STATE.update(available=True, url="http://x", sha256="ab")
assert "only apply to the installed IMPort" in updater.apply()     # from source it never installs anything
# the whole path as the frozen exe runs it: download, checksum, swap, relaunch (a .bat stands in for the exe)
import hashlib, sys
d = tempfile.mkdtemp(prefix="upd_")
exe = os.path.join(d, "app.bat")
open(exe, "w").write("echo old")
NEW_EXE = f'echo new> "{d}\\ran.txt"\r\nexit\r\n'.encode()  # absolute path: the relaunched copy starts in another folder
real_exe = sys.executable
sys.frozen, sys.executable = True, exe
try:
    updater.STATE.update(available=True, url=updater.API + "asset", sha256="0" * 64)
    assert "checksum" in updater.apply(exit_fn=lambda: None) and open(exe).read() == "echo old"  # wrong hash: refused, nothing swapped
    assert not os.path.exists(exe + ".new")
    updater.STATE["sha256"] = hashlib.sha256(NEW_EXE).hexdigest()
    # the relaunched IMPort must not inherit the old copy's temp-folder settings (it would fail to start)
    os.environ["_MEIPASS2"], os.environ["_PYI_APPLICATION_HOME_DIR"] = "gone", "gone"
    seen, real_popen = [], subprocess.Popen
    subprocess.Popen = lambda *a, **k: (seen.append(k.get("env")), real_popen(*a, **k))[1]
    try:
        assert updater.apply(exit_fn=lambda: None) is None
    finally:
        subprocess.Popen = real_popen
        del os.environ["_MEIPASS2"], os.environ["_PYI_APPLICATION_HOME_DIR"]
    e = seen[0]
    assert "_MEIPASS2" not in e and not any(k.startswith("_PYI") for k in e) and e["PYINSTALLER_RESET_ENVIRONMENT"] == "1", e
    for _ in range(50):
        if os.path.exists(os.path.join(d, "ran.txt")): break
        time.sleep(.2)
    assert open(exe, "rb").read() == NEW_EXE and os.path.exists(os.path.join(d, "ran.txt")), "update did not install and relaunch"
    # an installed copy: the update runs the downloaded installer, waits for it, then starts IMPort again
    d2 = tempfile.mkdtemp(prefix="upd_")
    exe2 = os.path.join(d2, "app.bat")
    open(os.path.join(d2, "unins000.exe"), "w").close()               # the uninstaller marks an installed copy
    open(exe2, "w").write(f'echo up> "{d2}\\relaunched.txt"\r\nexit\r\n')
    NEW_SETUP = f'echo setup> "{d2}\\setup_ran.txt"\r\nexit\r\n'.encode()
    sys.executable = exe2
    updater.SETUP_TMP = os.path.join(d2, "setup.bat")                 # a .bat stands in for IMPort-Setup.exe
    updater.STATE.update(available=True, url=updater.API + "setup", sha256=hashlib.sha256(NEW_SETUP).hexdigest())
    assert updater.apply(exit_fn=lambda: None) is None
    for _ in range(60):
        if os.path.exists(os.path.join(d2, "relaunched.txt")): break
        time.sleep(.2)
    assert os.path.exists(os.path.join(d2, "setup_ran.txt")), "the installer was not run"
    assert os.path.exists(os.path.join(d2, "relaunched.txt")), "IMPort was not started after the installer"
    # an installer that fails is reported on the next start, not silently retried forever
    os.remove(os.path.join(d2, "relaunched.txt"))
    NEW_SETUP = b"exit 1" + bytes([13, 10])
    updater.STATE.update(available=True, url=updater.API + "setup", sha256=hashlib.sha256(NEW_SETUP).hexdigest())
    assert updater.apply(exit_fn=lambda: None) is None
    for _ in range(80):
        if os.path.exists(os.path.join(d2, "relaunched.txt")): break
        time.sleep(.2)
    assert os.path.exists(updater.FAILED), "a failed installer was not recorded"
    REL = {"tag_name": "v99.0", "assets": [{"name": "IMPort-Setup.exe", "browser_download_url": "http://x/Setup", "digest": "sha256:cd"}]}
    updater.check(); assert updater.STATE["failed"] and "installer" in updater.STATE["failed"], updater.STATE
    os.remove(updater.FAILED)
finally:
    del sys.frozen
    sys.executable = real_exe
srv.shutdown()
d = tempfile.mkdtemp(prefix="upd_")
exe, new = os.path.join(d, "app.bat"), os.path.join(d, "app.bat.new")
open(exe, "w").write("echo old"); open(new, "w").write(f'echo new> "{d}\\ran.txt"\nexit\n')  # "exit": start opens .bat files in a cmd /K window
subprocess.run(["cmd", "/c", updater._swap_script(exe, new)], timeout=60)
for _ in range(50):
    if os.path.exists(os.path.join(d, "ran.txt")): break
    time.sleep(.2)
assert open(exe).read().startswith("echo new") and not os.path.exists(new), "swap failed"
assert os.path.exists(os.path.join(d, "ran.txt")), "new version was not relaunched"
assert "/T" not in open(updater._setup_script("s.exe", "IMPort.exe")).read().split("taskkill")[1].split(chr(10))[0]  # the script is a child of IMPort: killing the tree would kill the script
print("updater ok")

d, p = os.environ.get("TALLY_DRAWINGS"), os.environ.get("TALLY_PREVIOUS")
if d and p:
    out = os.path.join(tempfile.mkdtemp(), "m.xlsx")
    tally.run(d, out, p)
    wb = openpyxl.load_workbook(out)
    c = wb["Consolidated Details"]
    row = {str(c.cell(r, 2).value).strip(): r for r in range(4, c.max_row + 1)}
    assert c[f"H{row['SERVICE FLOOR']}"].value == 50 and c[f"M{row['SERVICE FLOOR']}"].value == 47  # R3 drawing (legend agrees)
    assert (c[f"M{row['FIFTH FLOOR']}"].value, c[f"N{row['FIFTH FLOOR']}"].value) == (2, 29)      # lobby vs bedside
    assert (c[f"M{row['EIGHTH FLOOR']}"].value, c[f"N{row['EIGHTH FLOOR']}"].value) == (3, 19)
    assert c[f"S{row['GROUND FLOOR']}"].value == 20                                                # CCTV carried
    old = openpyxl.load_workbook(p)
    assert [s for s in wb.sheetnames if s != "FIRST FLOOR"] == old.sheetnames                    # the user's own workbook
    assert "Tally Review" not in wb.sheetnames and os.path.exists(out.replace(".xlsx", "_review.xlsx"))
    assert c[f"X{row['FIRST FLOOR']}"].value == f"=SUM(P{row['FIRST FLOOR']}:S{row['FIRST FLOOR']})"  # inserted row has formulas
    assert f"X{row['FIRST FLOOR']}" in c[f"X{row['TOTAL']}"].value                              # and is in the TOTAL
    g5 = wb["5TH FLOOR"]
    rooms = [r for r in range(6, g5.max_row) if str(g5.cell(r, 2).value).startswith("GUEST ROOM")]
    assert len(rooms) == 29 and sum(g5.cell(r, 5).value == 2 for r in rooms) == 4                  # 29 rooms, 4 suites
    print("end-to-end ok")
print("ok")

# a legend with Symbol and Description columns but no Qty column still reads, row by row
R = lambda x0, y0, x1, y1: tally.fitz.Rect(x0, y0, x1, y1)
lw = [(R(100, 10, 160, 22), "Symbol"), (R(200, 10, 280, 22), "Description"), (R(200, 50, 260, 62), "TELEPHONE"), (R(200, 90, 280, 102), "Indoor"),
      (R(285, 90, 320, 102), "Wi-Fi"), (R(100, 52, 120, 60), "TEL"), (R(100, 92, 120, 100), "WIFI"), (R(200, 400, 300, 412), "ELSEWHERE")]
ls = [(w, r, 6, 0) for r, w in lw if w in ("TEL", "WIFI")]
rows, box = tally.read_legend(lw, ls)
assert [r["desc"] for r in rows] == ["TELEPHONE", "Indoor Wi-Fi"] and all(r["qty"] is None for r in rows)
assert [r["sig"][0] for r in rows] == ["TEL", "WIFI"]
print("legend without qty ok")

# two drawings for one floor are reported, not silently dropped
rv = []
tally.prepare([dict(path="a/GF.pdf", keys=[0], gnames=[]), dict(path="a/LOWER GF.pdf", keys=[0], gnames=[])], {"floors": {}, "cons": {}}, rv)
assert len(rv) == 1 and "GF.pdf and LOWER GF.pdf" in rv[0][7]
print("duplicate floors ok")

# --- Level 3 drawing: "LEVEL 3", the "Inroom" spelling, bathroom phones, guest rooms read from their labels ---
assert tally.floor_keys("LEVEL 3 ICT") == [3] and tally.floor_keys("LEVEL 03") == [3] and tally.floor_keys("LVL +127.00M") == []
rw = [(R(100, 10, 160, 22), "Symbol"), (R(200, 10, 280, 22), "Description"), (R(300, 10, 330, 22), "Qty."),
      (R(200, 50, 260, 62), "TELEPHONE"), (R(310, 50, 330, 62), "15"),
      (R(200, 90, 260, 102), "BATH"), (R(262, 90, 270, 102), "-"), (R(272, 90, 330, 102), "TELEPHONE"), (R(310, 90, 330, 102), "08"),
      (R(200, 130, 240, 142), "RJ-45"), (R(242, 130, 290, 142), "Inroom"), (R(292, 130, 310, 142), "Wi-Fi"), (R(312, 130, 330, 142), "09")]
rows, _ = tally.read_legend(rw, [])
by = {r["desc"]: r for r in rows}
assert by["TELEPHONE"]["item"] == "Telephone" and not by["TELEPHONE"]["bath"]
assert [r for r in rows if r["bath"]][0]["qty"] == 8 and [r for r in rows if r["bath"]][0]["item"] is None
assert [r for r in rows if "Inroom" in r["desc"]][0]["item"] == "In-Room WiFi"

Sym = tally.Sym
P = lambda tag, item, x, y: Sym(tag, item, x, y, 1.0)
syms = [P("TEL", "Telephone", 100, 110), P("TEL", "Telephone", 100, 210), P("TEL", "Telephone", 100, 310),   # three bedside phones
        P("TEL", "Telephone", 100, 900), P("TEL", "Telephone", 700, 700),                                   # two corridor / gym phones
        P("IPTV", "IPTV", 90, 120), P("IPTV", "IPTV", 90, 220), P("IPTV", "IPTV", 90, 320), P("IPTV", "IPTV", 700, 740),  # last one: the gym TV
        P("WAP", "In-Room WiFi", 85, 125), P("WAP", "In-Room WiFi", 85, 225), P("WAP", "In-Room WiFi", 85, 325)]
glab = [(3, 100, 300), (1, 100, 100), (2, 100, 200)]
lab = [("GYM 76.8M\u00b2", R(650, 720, 760, 740), 10, True)]
rooms, gnames, links, anchors, _, _ = tally.assign(syms, lab, True, None, glab, far=300)
assert gnames == ["GUEST ROOM NO. 01", "GUEST ROOM NO. 02", "GUEST ROOM NO. 03"]           # the drawing's own numbers
assert all(rooms[g]["Telephone"] == 1 and rooms[g]["IPTV"] == 1 and rooms[g]["In-Room WiFi"] == 1 for g in gnames)
assert rooms["GYM 76.8M\u00b2"]["IPTV"] == 1 and rooms["GYM 76.8M\u00b2"]["Telephone"] == 1   # the gym's TV and phone stay in the gym
assert rooms["COMMON AREA"]["Telephone"] == 1                                                    # a phone far from every room name
# equal counts of phones and labelled rooms keep the old way (rooms numbered clockwise from the phones)
rooms2, g2, _, _, _, _ = tally.assign(syms[:3] + syms[5:8] + syms[9:], [], True, None, [(5, 0, 0), (6, 0, 0), (7, 0, 0)])
assert g2 == ["GUEST ROOM NO. 01", "GUEST ROOM NO. 02", "GUEST ROOM NO. 03"]
print("level 3 rules ok")

# --- counting from the drawing only: tags and shapes together, symbols off the sheet, hist similarity ---
S2 = lambda item, x, y: tally.Sym("", item, x, y, 1.0)
tagged = [S2("IPTV", 0, 0), S2("IPTV", 16, 7), S2("Data", 300, 300)]
shaped = [S2("IPTV", 1, 1), S2("IPTV", 500, 500), S2("Data", 301, 299)]
u, c = tally.merge_found(tagged, shaped)
assert len(u) == 4 and c["IPTV"] == (2, 2) and c["Data"] == (1, 1)   # one-to-one: two back-to-back tags stay two; a shape-only find is added
u, c = tally.merge_found([], [S2("CO-AX", 5, 5), S2("CO-AX", 90, 90)])
assert len(u) == 2                                                    # a symbol with no tag is counted from its shape
doc = tally.fitz.open(); pg = doc.new_page(width=600, height=400)
pg.draw_rect(tally.fitz.Rect(20, 20, 580, 380)); pg.draw_rect(tally.fitz.Rect(100, 100, 150, 150))
fr = tally.sheet_frame(pg.get_cdrawings(), pg.rotation_matrix, pg.rect)
assert fr is not None and abs(fr.x0 - 20) < 1 and abs(fr.y1 - 380) < 1                 # the border, not the small box
assert tally.hist_sim(tally.collections.Counter({"a": 4, "b": 1}), tally.collections.Counter({"a": 8, "b": 2})) > 0.99
assert tally.hist_sim(tally.collections.Counter({"a": 4}), tally.collections.Counter({"b": 4})) == 0
print("drawing-only counting ok")

# check screen: hand corrections rebuild the counts, outdoor/wet rooms
S = tally.Sym
d0 = dict(path="x.pdf", keys=["FIRST"], size=(500, 500), lost=[(300.0, 300.0)], bsyms=[], unused=[], legend={},
          ctx=dict(labels=[("HE TOILET", R(100, 100, 140, 110), 9, True), ("LOBBY", R(200, 100, 240, 110), 9, True)], walls=None, glabels=[], far=None),
          syms=[S("D", "Data", 205, 120, 9), S("WIFI", "Indoor WiFi", 102, 112, 9), S("D", "Data", 210, 125, 9)])
d0.update(tally.summarize(d0))
assert d0["rooms"]["LOBBY"]["Indoor WiFi"] == 1 and "HE TOILET" not in d0["rooms"]     # a Wi-Fi point is never in a toilet
assert any("not part of any symbol" in f for f in d0["flags"])
e0 = tally.recount(d0, remove=[2], add=[("Telephone", 300, 300), (tally.BATH, 50, 50)], resolved=[])
assert e0["items"] == {"Indoor WiFi": 1, "Telephone": 1, "Data": 1} and e0["bath"] == 1 and e0["lost"] == []
assert [c[0] for c in e0["changes"]] == ["Removed", "Added", "Added"] and not any("not part of any" in f for f in e0["flags"])
d0["syms"].append(S("", "Outdoor WiFi", 90, 90, 0)); d0.update(tally.summarize(d0))
assert d0["rooms"]["COMMON AREA"]["Outdoor WiFi"] == 1                                   # outdoor only in an outdoor area
print("check screen ok")

# black room labels
assert tally.BLACKROOM.search("GUEST LIFT LOBBY") and not tally.SHAFT.search("GUEST LIFT LOBBY") and tally.SHAFT.search("GUEST LIFT")
assert tally.BLACKROOM.search("YOGA / OUTDOOR LANDSCAPED AREA") and tally.BLACKSKIP.search("GUEST ROOM-3") and tally.BLACKSKIP.search("1632 KG")
assert tally.WET.search("ELE.ROOM") and tally.WET.search("ELEC.ROOM") and not tally.WET.search("LOBBY")
print("black labels ok")

# rooms the user picks are final, and every symbol says which room it is in
assert d0["place"][tally.skey(d0["syms"][0])] == "LOBBY"
e1 = tally.recount(d0, move={0: "support pantry"})
assert e1["rooms"]["SUPPORT PANTRY"]["Data"] == 1 and e1["place"][tally.skey(d0["syms"][0])] == "SUPPORT PANTRY"
assert any(c[0].startswith("Room set to") for c in e1["changes"])
e2 = tally.recount(d0, add=[("Telephone", 5, 5, "gym")])
assert e2["rooms"]["GYM"]["Telephone"] == 1
print("rooms by hand ok")

# leftover IMPort.exe processes: every one except this process and its launcher
import app as _app
_csv = '"IMPort.exe","3732","Console","1","9,000 K"\r\n"IMPort.exe","3304","Console","1","90,000 K"\r\n"IMPort.exe","500","Console","1","9,000 K"\r\n"notepad.exe","7","Console","1","1 K"\r\n'
assert _app.leftover_pids(_csv, 3304, 500) == [3732] and _app.leftover_pids("INFO: No tasks are running.", 1, 2) == []
print("leftovers ok")


# look-and-read: the nearest name with no wall between, and how sure that is
w2 = tally.Walls([{"layer": "A-WALL", "items": [("l", (50, 0), (50, 100))]}], tally.fitz.Identity)
pl = lambda n, x, y: (n, tally.fitz.Rect(x - 5, y - 3, x + 5, y + 3), 4, False)
sy = tally.Sym("TEL", "Telephone", 60, 50, 1)
n, r, how, alt = tally.pick_room(sy, [pl("GYM", 20, 50), pl("PANTRY", 85, 50)], w2)
assert (n, how, alt) == ("PANTRY", "clear", None)                                 # the gym is nearer, but a wall is in the way
n, r, how, alt = tally.pick_room(sy, [pl("A ROOM", 70, 20), pl("B ROOM", 70, 80)], w2)
assert how == "unsure" and alt in ("A ROOM", "B ROOM")                           # two names equally close: ask
n, r, how, alt = tally.pick_room(sy, [pl("GYM", 20, 50)], w2)
assert (n, how) == ("GYM", "weak")                                               # the only name is behind a wall
n, r, how, alt = tally.pick_room(sy, [pl("GYM", 70, 50)], None)
assert how == "weak"                                                             # no wall lines in the drawing: can't tell
print("look and read ok")

# a copy left open sees a new version: the cheap check reads the tag from the releases page redirect, asks the API only when it is newer
import http.server, json, threading, updater
TAG, CALLS = ["v1.0"], []
RELX = {"tag_name": "v99.0", "assets": [{"name": "IMPort.exe", "browser_download_url": "http://x/IMPort.exe", "digest": "sha256:ab"}]}
class H2(http.server.BaseHTTPRequestHandler):
    def do_HEAD(self):
        self.send_response(302); self.send_header("Location", "http://x/releases/tag/" + TAG[0]); self.end_headers()
    def do_GET(self):
        CALLS.append(self.path); self.send_response(200); self.end_headers(); self.wfile.write(json.dumps(RELX).encode())
    def log_message(self, *a): pass
srv2 = http.server.HTTPServer(("127.0.0.1", 0), H2); threading.Thread(target=srv2.serve_forever, daemon=True).start()
base = f"http://127.0.0.1:{srv2.server_port}/"
old_api, old_def, old_page = updater.API, updater._DEFAULT_API, updater.LATEST_PAGE
updater.API = updater._DEFAULT_API = base + "api"; updater.LATEST_PAGE = base + "latest"
assert updater.latest_tag() == "v1.0"
updater.check(); assert not updater.STATE["available"] and CALLS == [], (updater.STATE, CALLS)     # nothing newer: no API call
TAG[0] = "v99.0"; updater.check(); assert updater.STATE["available"] and len(CALLS) == 1, (updater.STATE, CALLS)
updater.check(); assert len(CALLS) == 1                                                            # already offered: no second call
srv2.shutdown(); updater.API, updater._DEFAULT_API, updater.LATEST_PAGE = old_api, old_def, old_page
updater.STATE.update(available=False, version=None, url=None, sha256=None)
print("live update check ok")

# readers: a drawing read in another process comes back exactly as read here, and a failing reader is not fatal
import pickle as _pk
assert tally.worker_count(1) == 1 and 1 <= tally.worker_count(10) <= 3
os.environ["TALLY_WORKERS"] = "1"; assert tally.worker_count(5) == 1; del os.environ["TALLY_WORKERS"]
_tmp = tempfile.mkdtemp()
open(os.path.join(_tmp, "k.json"), "w").write("{}")
assert tally.worker_main([os.path.join(_tmp, "missing.pdf"), os.path.join(_tmp, "o.pkl"), os.path.join(_tmp, "k.json")]) == 1   # reports, does not crash
assert os.path.exists(os.path.join(_tmp, "o.pkl.err"))
_got = tally.read_in_workers([os.path.join(_tmp, "a.pdf"), os.path.join(_tmp, "b.pdf")], {}, lambda *a: None, 4) if tally.worker_count(2) > 1 else {}
assert _got == {}                                                               # both fail in their reader: left for the caller to read, one by one
_d = {"syms": [tally.Sym("TEL", "Telephone", 1.0, 2.0, 3)], "ctx": {"walls": tally.Walls([{"layer": "A-WALL", "items": [("l", (0, 0), (0, 9))]}], tally.fitz.Identity)}}
assert _pk.loads(_pk.dumps(_d, protocol=4))["ctx"]["walls"].crossed(-20, 4, 20, 4) == 1   # what a reader hands back survives the trip
print("readers ok")

# log: errors in a request are written to the log and answered as JSON
import app as _a2
_h = _a2.logging.handlers if hasattr(_a2.logging, "handlers") else None
_cl = _a2.app.test_client()
_H = {"Host": f"127.0.0.1:{_a2.PORT}", "Origin": f"http://127.0.0.1:{_a2.PORT}"}
_r = _cl.get("/api/log", headers=_H)
assert _r.status_code == 200 and "path" in _r.get_json() and isinstance(_r.get_json()["lines"], list)
print("log ok")

# ---- security
# text from a drawing never becomes a formula
assert tally.safe_cell('=HYPERLINK("http://x","y")') == "'=HYPERLINK(\"http://x\",\"y\")" and tally.safe_cell("+1+1") == "'+1+1" and tally.safe_cell("@SUM(A1)") == "'@SUM(A1)"
assert tally.safe_cell("GYM 76.8M\u00b2") == "GYM 76.8M\u00b2" and tally.safe_cell("A\x00B\x07C") == "ABC" and tally.safe_cell(None) == ""
_dd = dict(path="x.pdf", keys=["FIRST"], size=(500, 500), lost=[], bsyms=[], unused=[], legend={}, ctx=dict(labels=[], walls=None, glabels=[], far=None),
           syms=[tally.Sym("D", "Data", 5, 5, 9)])
_dd.update(tally.summarize(_dd))
assert "'=CMD()" in tally.recount(_dd, move={0: "=cmd()"})["rooms"]                # a room typed on the check screen is cleaned too

# the update only comes from this project's https release address, and the script re-checks the file before running it
_old = (updater.ALLOWED, updater.ALLOWED_HOSTS)
updater.ALLOWED, updater.ALLOWED_HOSTS = ("https://github.com/Aditya20030420/IMPort-releases/releases/download/",), ("github.com", "githubusercontent.com")
updater.STATE.update(available=True, url="https://evil.example/IMPort.exe", sha256="ab")
sys.frozen = True
try:
    assert "trust" in updater.apply(exit_fn=lambda: None)
finally:
    del sys.frozen
    updater.ALLOWED, updater.ALLOWED_HOSTS = _old
    updater.STATE.update(available=False, url=None, sha256=None)
_d3 = tempfile.mkdtemp(prefix="upd_")
_setup, _exe = os.path.join(_d3, "setup.bat"), os.path.join(_d3, "app.bat")
open(_setup, "w").write(f'echo ran> "{_d3}\\installer_ran.txt"\r\nexit\r\n'); open(_exe, "w").write(f'echo up> "{_d3}\\relaunched.txt"\r\nexit\r\n')
subprocess.run(["cmd", "/c", updater._setup_script(_setup, _exe, "0" * 64)], timeout=90)      # wrong checksum: the installer must not run
for _ in range(60):
    if os.path.exists(os.path.join(_d3, "relaunched.txt")): break
    time.sleep(.2)
assert not os.path.exists(os.path.join(_d3, "installer_ran.txt")), "an installer with the wrong checksum was run"
assert os.path.exists(updater.FAILED) and "checksum" in open(updater.FAILED).read()
os.remove(updater.FAILED)

# uploads: archives are limited and tidied, files must be what they say
import io, zipfile, app as _ap
_z = os.path.join(tempfile.mkdtemp(), "t.zip")
with zipfile.ZipFile(_z, "w") as zf:
    zf.writestr("good.pdf", b"%PDF-1.4 ok"); zf.writestr("bad.pdf", b"not a pdf"); zf.writestr("run.exe", b"MZ"); zf.writestr("sub/deep.pdf", b"%PDF-1.7 ok")
_dest = tempfile.mkdtemp(); _ap.unpack(_z, _dest)
_left = sorted(os.path.relpath(os.path.join(b, f), _dest) for b, _, fs in os.walk(_dest) for f in fs)
assert _left == ["good.pdf", os.path.join("sub", "deep.pdf")], _left                 # only real PDFs stay
_lim = _ap.MAX_FILES; _ap.MAX_FILES = 2
try:
    _ap.unpack(_z, tempfile.mkdtemp()); assert False, "too many files accepted"
except ValueError as e:
    assert "limit" in str(e)
_ap.MAX_FILES = _lim; _lim = _ap.MAX_UNPACKED; _ap.MAX_UNPACKED = 10
try:
    _ap.unpack(_z, tempfile.mkdtemp()); assert False, "an oversized archive was accepted"
except ValueError as e:
    assert "3 GB" in str(e)
_ap.MAX_UNPACKED = _lim
_c = _ap.app.test_client(); _Hd = {"Host": f"127.0.0.1:{_ap.PORT}", "Origin": f"http://127.0.0.1:{_ap.PORT}"}
_r = _c.post("/api/run", headers=_Hd, data={"drawings": (io.BytesIO(b"hello"), "note.txt")}, content_type="multipart/form-data")
assert _r.status_code == 400 and "PDF" in _r.get_json()["error"], _r.get_json()
_r = _c.post("/api/run", headers=_Hd, data={"drawings": (io.BytesIO(b"not a pdf at all"), "x.pdf")}, content_type="multipart/form-data")
assert _r.status_code == 400 and "doesn't contain a PDF" in _r.get_json()["error"]
_r = _c.post("/api/run", headers=_Hd, data={"drawings": (io.BytesIO(b"%PDF-1.4"), "x.pdf"), "previous": (io.BytesIO(b"<html>"), "m.xlsx")}, content_type="multipart/form-data")
assert _r.status_code == 400 and "xlsx" in _r.get_json()["error"]

# the page carries a strict content-security policy, and nothing from outside can run
_r = _c.get("/", headers=_Hd); _csp = _r.headers["Content-Security-Policy"]
assert "default-src 'none'" in _csp and "frame-ancestors 'self'" in _csp and "'unsafe-inline'" not in _csp.split("style-src-attr")[0], _csp
import re as _re
_nonce = _re.search(r"script-src 'nonce-([^']+)'", _csp).group(1)
_html = _r.get_data(as_text=True)
assert all(f'nonce="{_nonce}"' in t for t in _re.findall(r"<(?:script|style)\b[^>]*>", _html)), "a script or style tag has no nonce"
assert _r.headers["X-Content-Type-Options"] == "nosniff" and _r.headers["X-Frame-Options"] == "SAMEORIGIN"
assert _c.get("/api/update", headers=_Hd).headers["Cache-Control"] == "no-store"
print("security ok")

# a reader started with the wrong arguments stops quietly
assert tally.worker_main([]) == 2 and tally.worker_main(["a b", "c", "d", "e"]) == 2 and tally.worker_main(["x.pdf", "o.pkl"]) == 2
print("reader arguments ok")

# a villa: two TV points and phones named from the drawing's own bedroom labels, not "GUEST ROOM NO."
_S = tally.Sym
_vs = [_S("IPTV", "IPTV", 100, 100, 5), _S("WAP", "In-Room WiFi", 110, 108, 5), _S("IPTV", "CO-AX", 108, 95, 5),
       _S("IPTV", "IPTV", 500, 100, 5), _S("WAP", "In-Room WiFi", 510, 108, 5), _S("IPTV", "CO-AX", 508, 95, 5),
       _S("TEL", "Telephone", 90, 140, 5), _S("TEL", "Telephone", 520, 140, 5)]
_vl = [("BED ROOM-1", tally.fitz.Rect(60, 120, 120, 140), 10, 0), ("BED ROOM-2", tally.fitz.Rect(470, 120, 530, 140), 10, 0),
       ("CONSOLE", tally.fitz.Rect(300, 100, 340, 110), 10, 0)]
assert tally.villa_like(_vs, _vl, [])
_rooms, _gn, *_ = tally.assign(_vs, _vl, False, None, [], sets=True)
assert _gn == ["BED ROOM-1", "BED ROOM-2"] and "CONSOLE" not in _rooms, (_gn, list(_rooms))
assert all(_rooms[n]["In-Room WiFi"] == 1 and _rooms[n]["IPTV"] == 1 and _rooms[n]["CO-AX"] == 1 and _rooms[n]["Telephone"] == 1 for n in _gn)
print("villa rooms ok")
