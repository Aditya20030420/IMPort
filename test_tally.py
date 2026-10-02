"""python test_tally.py  -- rule checks, plus an end-to-end run when the Ghaziabad reference set is available
(set TALLY_DRAWINGS to the PDF folder and TALLY_PREVIOUS to the V1.0 matrix)."""
import os, tempfile
import openpyxl
import tally

assert tally.floor_keys("6TH & 7TH GUEST FLOOR") == [6, 7]
assert tally.floor_keys("SECOUND  FLOOR") == [2] and tally.floor_keys("FOUTH FLOOR") == [4]
assert tally.floor_keys("BASEMENT 02") == [-2] and tally.floor_keys("SERVER ROOM (1st Floor)") == [100]
assert tally.floor_keys("SERVICE FLOOR") == []  # paired with the leftover floor sheet instead

assert tally.switch_mix(49) == (1, 1) and tally.switch_mix(29) == (0, 1) and tally.switch_mix(14) == (1, 0)
assert tally.switch_mix(0) == (0, 0) and tally.switch_mix(96) == (0, 2)
assert tally.pick_rack(9) == "AM" and tally.pick_rack(22) == "AN" and tally.pick_rack(60) == "AP"

assert tally.score("GAURD ROOM", "GUARD ROOM") >= 0.88
assert tally.score("LIFT LOBBY", "GUEST LIFT LOBY") > tally.score("LIFT LOBBY", "SERVICE LIFT LOBBY") >= 0.88
assert tally.score("DIR. OF FINANCE", "DIRECTOR OF FINANCE") >= 0.88
assert tally.score("STAFF ENTRY", "STAFF PANTRY") < 0.88
assert tally.score("SERVICE COUNTER 01", "SERVICE COUNTER 02") == 0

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
