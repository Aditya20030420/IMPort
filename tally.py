"""Tally IMPCE ICT-layout drawings into the passive port-matrix workbook.

    python tally.py DRAWINGS_DIR OUT.xlsx [--previous OLD.xlsx]   build matrix + OUT_review.pdf
    python tally.py diff OLD.xlsx NEW.xlsx                         what changed between two matrices
    python app.py                                                  the same, in a browser UI

Per drawing: floor(s) from the title block, legend rows (description -> qty), each plan
symbol matched to its legend row by tag text + colour, symbols assigned to rooms (nearest
room label; guest rooms clustered around their bedside phone). The workbook is built from
template.xlsx (IMPCE format). Legend qty is the truth for the Consolidated sheet; manual
columns (CCTV, panic, ACS, plates, risers, racks, switches) are carried from --previous by
floor and room name. Anything uncertain is listed in the "Tally Review" sheet, and
OUT_review.pdf draws every symbol -> room link so the assignment can be checked by eye.
"""
import collections, difflib, glob, math, os, re, sys
from copy import copy

import fitz, numpy as np, openpyxl
from openpyxl.styles import Font
from scipy.optimize import linear_sum_assignment

TEMPLATE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "template.xlsx")
TAGS = {"D": "Data", "TEL": "Telephone", "WIFI": "Indoor WiFi", "DS": "Digital Signage", "IPTV": "IPTV", "WAP": "In-Room WiFi"}
# item -> (legend keywords, floor-sheet col, consolidated col); first keyword hit wins, so specific ones go first
ITEMS = {
    "In-Room WiFi": (("in-room",), "E", "P"),
    "Indoor WiFi": (("indoor",), "F", "Q"),
    "Outdoor WiFi": (("outdoor",), "G", "R"),
    "Digital Signage": (("digital",), "J", "I"),
    "IPTV": (("iptv",), "H", "K"),
    "Telephone": (("telephone",), "D", "M"),
    "CO-AX": (("co-ax", "coax", "rg6"), "I", "T"),
    "Data": (("data",), "C", "H"),
}
DCOLS = "CDEFGHIJ"                                   # floor-sheet columns that come from the drawing
MANUAL = {"K": "S", "M": "J", "N": "U", "O": "V"}    # floor col -> consolidated col (CCTV, ACS, single, dual)
FLOOR_HDR = [("in-room", "E"), ("indoor", "F"), ("outdoor", "G"), ("data", "C"), ("telephone", "D"), ("iptv", "H"),
             ("co-ax", "I"), ("digital", "J"), ("cctv", "K"), ("panic", "L"), ("acs", "M"), ("single", "N"), ("dual", "O")]
SIZING = ["AI", "AJ", "AK", "AM", "AN", "AO", "AP", "AQ", "AS", "AT", "AU", "AV", "AW"]
MERGED = ["X", "Y", "Z", "AA", "AB", "AC", "AD", "AE", "AF", "AG", "AH", "AI", "AJ", "AK", "AL", "AM", "AN", "AO",
          "AP", "AQ", "AS", "AT", "AU", "AV", "AW", "AX"]
RACKS = [("AM", 15), ("AN", 24), ("AO", 36), ("AP", 42)]
RACK_SPARE_U = 2  # ponytail: calibration knob, fit rule "units + 2U <= rack"; IMPCE's own picks vary (13U went in a 24U)
ORD = ("FIR", "SEC", "THI", "FOU", "FIF", "SIX", "SEV", "EIG", "NIN", "TEN")
NOISE = re.compile(r"^(UP|DN|M|X'?|(SERVICE-?\d*\s*)?LIFT(-\d+)?( PIT.*)?|SERVICE-\d+|W\d+|SD\d+|D\d+|R\d*|L\.L.*|C\.L.*"
                   r"|LVL.*|SLOPE.*|RAMP.*|SECTION.*|.*EXPANSION JOINT|BOTTOM|- UP TO BEAM|PLANTER|PROJECTION.*|.*LINE"
                   r"|FROM .*|FHC)$")
DIMS = re.compile(r"\d+(\.\d*)?\s*SQ\.?\s*(MTR|MT|M|FT)\.?|\bSQ\.?\s*(MTR|MT|M|FT)\b\.?|\d+(\.\d+)?\s*SQFT\.?"
                  r"|\d+\s*[Xx]\s*\d+(\s*MM)?|\(.*?\)|\(.*$|\d+\s*MM\b\.?|\bMM\b|\bWIDE\b|\bX\b"
                  r"|\d+(\.\d+)?\s*(R\.?\s*)?MT\b\.?|\bMT\b|\d+\s*PAX\b\.?|\bPAX\b|\s-\s*$", re.I)
ROOMWORD = re.compile(r"\b(CORRIDOR|LOBBY|LOBY|ROOM|OFFICE|STORE|HALL|AREA|KITCHEN|TOILETS?|WASHROOM|STAIRCASE|STAIRS"
                      r"|RECEPTION|RESTAURANT|BAR|CAFE|GYM|SPA|POOL|TERRACE|MANAGER|DESK|PANTRY|LAUNDRY)\b")
FURNITURE = re.compile(r"\b(TABLE|BED|SOFA|WARDROBE|MACHINE|SAFE|RACK|SHELVES|SHELF|RUG|LEDGE|CHAIR|CUPBOARD|STORAGE"
                       r"|WINDOW|PANEL|MIRROR|CUBICLE|BENCH|NICHE|VANITY|WC|SHOWER|BATHTUB|TV|MINI ?BAR|PLANTER|BOX"
                       r"|WALL|STOOL|CABINET|SINK)\b")
Sym = collections.namedtuple("Sym", "tag item x y size")


# ---------- drawings ----------

def gray(c):
    r, g, b = c >> 16 & 255, c >> 8 & 255, c & 255
    return r == g == b and 0 < r < 255  # architect's layers are grey; ICT symbols are black or coloured


def floor_keys(s):
    """'6TH & 7TH GUEST FLOOR' -> [6, 7]. Basement n -> -n, ground 0, terrace 99, server room 100."""
    s = s.upper()
    for word, k in (("SERVER", 100), ("TERRACE", 99), ("GROUND", 0)):
        if word in s:
            return [k]
    b = re.search(r"BASEMENT\s*0?(\d+)", s)
    if b:
        return [-int(b.group(1))]
    k = [int(n) for n in re.findall(r"\b(\d+)\s*(?:ST|ND|RD|TH)\b", s)]
    k += [ORD.index(w[:3]) + 1 for w in re.findall(r"\b(FIRST|SECO?U?ND|THIRD|FOU?R?TH|FIFTH|SIXTH|SEVENTH|EIGHTH|NINTH|TENTH)\b", s)]
    return sorted(set(k))


def floor_name(k):
    if k < 0:
        return f"BASEMENT {-k} FLOOR"
    return {0: "GROUND FLOOR", 99: "TERRACE FLOOR", 100: "SERVER ROOM"}.get(
        k, ("FIRST SECOND THIRD FOURTH FIFTH SIXTH SEVENTH EIGHTH NINTH TENTH".split()[k - 1] if k <= 10 else f"{k}TH") + " FLOOR")


def rdist(x, y, r):
    return math.hypot(max(r.x0 - x, 0, x - r.x1), max(r.y0 - y, 0, y - r.y1))


def title_block(words):
    def find(a, b):  # word a directly followed by b on the same line
        for r, w in words:
            if w == a and any(w2 == b and abs(r2.y0 - r.y0) < 5 and 0 < r2.x0 - r.x1 < 40 for r2, w2 in words):
                return r
    dt, pt, rv = find("DRAWING", "TITLE"), find("PROJECT", "TITLE"), find("REVISION", "NO")
    if not dt:
        return None, "", "", "", ""

    def block(y0, stop):
        lines = collections.defaultdict(list)
        for r, w in words:
            if r.x0 >= dt.x0 - 20 and r.y0 > y0 + 5:
                lines[round(r.y0 / 8)].append((r.x0, w))
        out = []
        for k in sorted(lines):
            t = " ".join(w for _, w in sorted(lines[k]))
            if stop(t):
                break
            out.append(t)
        return " ".join(out)

    title = block(dt.y0, lambda t: re.search(r"\d\d-\d\d-\d{4}|DATE", t))
    title = re.sub(r"\s+", " ", re.sub(r"\bITI?\b|\bLAYOUT\b|[-:]", " ", title)).strip()
    project = block(pt.y0, lambda t: "ICT" in t or "CONSULTANT" in t) if pt else ""
    dwg = next((w for r, w in words if re.fullmatch(r"[A-Z0-9]+(/[A-Z0-9]+){3,}", w)), "")
    rev = next((w for r, w in words if rv and re.fullmatch(r"R\d+", w) and abs(r.y0 - rv.y0) < 10 and r.x0 > rv.x0), "")
    return dt.x0 - 20, title, project, dwg, rev


def read_legend(words, spans):
    hdr = {}
    for r, w in words:
        k = w.lower().strip(":-.")
        if k in ("qty", "description", "symbol", "sym"):
            hdr[k] = r
    if "qty" not in hdr or "description" not in hdr:
        raise ValueError("legend table (Description / Qty) not found")
    d, q = hdr["description"], hdr["qty"]
    xs = hdr.get("symbol", hdr.get("sym", fitz.Rect(d.x0 - 330, 0, 0, 0))).x0 - 20
    nums, last = [], d.y1
    for r, w in sorted(((r, w) for r, w in words if re.fullmatch(r"\d{1,3}", w) and abs(r.x0 - q.x0) < 40 and r.y0 > d.y1),
                       key=lambda t: t[0].y0):
        if r.y0 - last > 250:  # past the bottom of the table
            break
        nums.append((r, int(w)))
        last = r.y1
    ys = [(r.y0 + r.y1) / 2 for r, _ in nums]
    rows = []
    for i, (r, n) in enumerate(nums):
        top = (ys[i - 1] + ys[i]) / 2 if i else d.y1
        bot = (ys[i] + ys[i + 1]) / 2 if i + 1 < len(ys) else ys[i] + (ys[i] - top)
        inband = lambda rr: top <= (rr.y0 + rr.y1) / 2 < bot
        desc = " ".join(w for rr, w in sorted(words, key=lambda t: (round(t[0].y0), t[0].x0))
                        if inband(rr) and d.x0 - 10 <= rr.x0 < q.x0 - 5)
        if not desc:
            continue
        sig = next(((t, c) for t, rr, _, c in spans if t in TAGS and inband(rr) and xs <= rr.x0 < d.x0), None)
        item = next((it for it, (keys, _, _) in ITEMS.items() if any(k in desc.lower() for k in keys)), None)
        rows.append(dict(desc=desc, qty=n, item=item, sig=sig))
    box = fitz.Rect(xs, d.y0 - 150, q.x1 + 40, bot if nums else d.y1 + 50)
    return rows, box


def room_labels(lines):
    """Stack grey text lines into room labels. Area-tagged (SQM) labels are rooms, furniture words are not,
    room words are; anything else must be near the font size of the area-tagged room names."""
    groups = []
    for t, r, sz in sorted(lines, key=lambda l: (l[1].y0, l[1].x0)):
        for g in groups:
            gr = g[1]
            if abs(g[2] - sz) < 2.5 and 0 <= r.y0 - gr.y1 < 0.9 * sz and \
                    abs((r.x0 + r.x1) - (gr.x0 + gr.x1)) / 2 < max(gr.width, r.width) / 2 + sz:
                g[0].append((t, sz))
                g[1] = gr | r
                break
        else:
            groups.append([[(t, sz)], fitz.Rect(r), sz])
    out = []
    for ts, r, _ in groups:
        area = any(re.search(r"SQ\.?\s*M", t, re.I) for t, _ in ts)
        keep = [(t, z) for t, z in ts if not NOISE.match(t.strip().upper()) and re.search(r"[A-Za-z]", DIMS.sub(" ", t))]
        name = re.sub(r"\s+", " ", DIMS.sub(" ", " ".join(t for t, _ in keep))).strip(" -.:,").upper()
        if re.search(r"[A-Z]{3}", name) and len(name.split()) <= 7:  # longer is a drawing note, not a room
            out.append((name, r, max(z for _, z in keep), area))
    sizes = sorted(o[2] for o in out if o[3]) or [max((o[2] for o in out), default=0)]
    thr = 0.8 * sizes[len(sizes) // 2]
    return [o for o in out if o[3] or (not FURNITURE.search(o[0]) and (ROOMWORD.search(o[0]) or o[2] >= thr))]


def assign(syms, labels, guest):
    """-> rooms {name: Counter(item)}, guest room names, links [(x, y, tx, ty, item)], anchors {name: (x, y)}"""
    rooms, links, anchors, gnames, rest = collections.defaultdict(collections.Counter), [], {}, [], syms
    if guest:
        # guest-room outlets are one CAD block at one scale: the dominant size of each tag is the guest-room one
        dom = {t: collections.Counter(s.size for s in syms if s.tag == t).most_common(1)[0][0]
               for t in ("TEL", "IPTV", "WAP") if any(s.tag == t for s in syms)}
        pick = lambda t: [s for s in syms if s.tag == t and s.size == dom.get(t)]
        tel, tv, wap = pick("TEL"), pick("IPTV"), pick("WAP")
        if tel and len(tv) <= 2 * len(tel):
            # number clockwise round the floor from the top-left room (IMPCE's order on the Ghaziabad sheets)
            cx, cy = sum(s.x for s in tel) / len(tel), sum(s.y for s in tel) / len(tel)
            start = math.atan2(min(s.y for s in tel) - cy, min(s.x for s in tel) - cx)
            order = sorted(range(len(tel)), key=lambda i: (math.atan2(tel[i].y - cy, tel[i].x - cx) - start) % (2 * math.pi))
            name = {i: f"GUEST ROOM NO. {n:02d}" for n, i in enumerate(order, 1)}
            gnames = [name[i] for i in order]
            for i, s in enumerate(tel):
                rooms[name[i]][s.item] += 1
                anchors[name[i]] = (s.x, s.y)
            used = tel
            if tv:
                # every bedside phone takes one TV, suites a second: global min-distance assignment, because
                # mirrored rooms put two TVs back to back and nearest-phone alone can't tell them apart
                D = np.array([[math.hypot(a.x - b.x, a.y - b.y) for b in tel] for a in tv])
                ri, ci = linear_sum_assignment(np.hstack([D - 1e6, D]))
                room_of_tv = {a: c % len(tel) for a, c in zip(ri, ci)}
                for a, j in room_of_tv.items():
                    rooms[name[j]][tv[a].item] += 1
                    links.append((tv[a].x, tv[a].y, tel[j].x, tel[j].y, tv[a].item))
                for w in wap:
                    a = min(room_of_tv, key=lambda a: math.hypot(w.x - tv[a].x, w.y - tv[a].y))
                    rooms[name[room_of_tv[a]]][w.item] += 1
                    links.append((w.x, w.y, tel[room_of_tv[a]].x, tel[room_of_tv[a]].y, w.item))
                used = tel + tv + wap
            ids = set(map(id, used))
            rest = [s for s in syms if id(s) not in ids]
    for s in rest:
        # ponytail: nearest label ignores walls; a desk by a partition can land in the next room. Upgrade path:
        # reject label links that cross a wall line. The review PDF shows every link so misses are easy to spot.
        if labels:
            n, r, _, _ = min(labels, key=lambda l: rdist(s.x, s.y, l[1]))
            tx, ty = (r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2
        else:
            n, tx, ty = "GENERAL", s.x, s.y
        rooms[n][s.item] += 1
        anchors.setdefault(n, (tx, ty))
        links.append((s.x, s.y, tx, ty, s.item))
    return rooms, gnames, links, anchors


def read_drawing(path):
    page = fitz.open(path)[0]
    M = page.rotation_matrix  # work in the orientation the sheet is viewed in
    words = [(fitz.Rect(w[:4]) * M, w[4]) for w in page.get_text("words")]
    spans, lines = [], []
    for b in page.get_text("dict")["blocks"]:
        for l in b.get("lines", []):
            g = []
            for s in l["spans"]:
                t = s["text"].strip()
                if t:
                    r = fitz.Rect(s["bbox"]) * M
                    spans.append((t, r, s["size"], s["color"]))
                    if gray(s["color"]) and s["size"] >= 4.5:
                        g.append((t, r, s["size"]))
            if g:
                r = fitz.Rect(g[0][1])
                for _, rr, _ in g[1:]:
                    r |= rr
                lines.append((" ".join(t for t, _, _ in g), r, max(sz for _, _, sz in g)))
    tb_x, title, project, dwg, rev = title_block(words)
    keys = floor_keys(title or "") or floor_keys(os.path.basename(path))
    if not keys:
        raise ValueError(f"can't tell the floor from title '{title}' or file name")
    legend, box = read_legend(words, spans)
    sig_item = {r["sig"]: r["item"] for r in legend if r["sig"] and r["item"]}
    by_text = collections.defaultdict(set)
    for (t, _), it in sig_item.items():
        by_text[t].add(it)
    syms = []
    for t, r, sz, c in spans:
        if t in TAGS and not gray(c) and not box.intersects(r) and r.x0 < (tb_x or 1e9):
            it = sig_item.get((t, c)) or (next(iter(by_text[t])) if len(by_text[t]) == 1 else TAGS[t])
            syms.append(Sym(t, it, (r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2, round(sz, 1)))
    leg, plan = collections.Counter(), collections.Counter(s.item for s in syms)
    for r in legend:
        if r["item"]:
            leg[r["item"]] += r["qty"]
    # count what is drawn; the legend is only a cross-check. Symbols with no text tag (co-ax) can't be
    # counted from the plan text, so those fall back to the legend.
    untagged = {r["item"] for r in legend if r["item"]} - {r["item"] for r in legend if r["sig"]} - set(plan)
    items = {it: leg[it] if it in untagged else plan[it] for it in ITEMS if it in leg or plan[it]}
    guest = "In-Room WiFi" in items
    rooms, gnames, links, anchors = assign(syms, room_labels(lines), guest)
    budget = items.get("CO-AX", 0)  # co-ax sits with a TV; guest rooms first, capped at the legend qty
    for n in gnames + sorted(set(rooms) - set(gnames)):
        c = min(rooms[n]["IPTV"], budget)
        if c:
            rooms[n]["CO-AX"] = c
            budget -= c
    flags = [f"legend row not mapped to a matrix column: {r['desc']} ({r['qty']})" for r in legend if not r["item"]]
    for it in items:
        if it in untagged:
            flags.append(f"{it}: symbol has no text tag to count on the plan; legend qty {leg[it]} used")
        elif it not in leg:
            flags.append(f"{it}: {plan[it]} symbols on plan but no legend row")
        elif plan[it] != leg[it]:
            flags.append(f"{it}: {plan[it]} symbols on plan vs legend {leg[it]}; plan count used")
        placed = sum(c[it] for c in rooms.values())
        if placed != items[it]:
            flags.append(f"{it}: {placed} placed in rooms vs floor total {items[it]}")
    bedside = sum(rooms[n]["Telephone"] for n in gnames) if gnames else None
    return dict(path=path, keys=keys, title=title, project=project, dwg=dwg, rev=rev, legend=leg, plan=plan,
                items=items, rooms=rooms, gnames=gnames, bedside=bedside, links=links, anchors=anchors, flags=flags)


# ---------- previous matrix ----------

def norm(s):
    return re.sub(r"\s+", " ", re.sub(r"[^A-Z0-9]+", " ", str(s).upper())).strip()


def score(a, b):
    a, b = norm(a), norm(b)
    if re.findall(r"\d+", a) != re.findall(r"\d+", b):
        return 0  # SERVICE COUNTER 01 is not 02
    s = difflib.SequenceMatcher(None, a, b).ratio()
    ta, tb = sorted((a.split(), b.split()), key=len)
    close = lambda t: any(difflib.SequenceMatcher(None, t, u).ratio() >= 0.8 or
                          (min(len(t), len(u)) >= 3 and (u.startswith(t) or t.startswith(u))) for u in tb)  # DIR ~ DIRECTOR
    # every word of the shorter name close to a word of the longer (LIFT LOBBY ~ GUEST LIFT LOBY); ties -> closer spelling.
    # Otherwise whole-name similarity must be high: STAFF ENTRY is not STAFF PANTRY.
    return 0.9 + s / 100 if ta and all(map(close, ta)) else s


def num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0


def name_col(ws, hr):  # room names sit under "Area" (col C on sheets that add a Location column), else col B
    return next((c.column for c in ws[hr] if str(c.value).strip().lower() == "area"), 2)


def read_previous(path):
    wb = openpyxl.load_workbook(path)
    prev = dict(title=None, floors={}, cons={}, groups=[], spare={})
    for ws in wb:
        if ws.title in ("Consolidated Details", "Tally Review"):
            continue
        hr = next((r for r in range(1, 8) if any(str(c.value).strip() == "Data" for c in ws[r])), None)
        keys = floor_keys(ws.title) or floor_keys(str(ws["A2"].value))
        if not hr or not keys:
            continue
        cols = {}
        for c in ws[hr]:
            h = str(c.value or "").lower()
            col = next((v for k, v in FLOOR_HDR if k in h), None)
            if col and col not in cols.values():
                cols[c.column] = col
        rows, nc = [], name_col(ws, hr)
        for r in range(hr + 1, ws.max_row + 1):
            name = ws.cell(r, nc).value
            if str(name).strip().upper() == "TOTAL" or any(str(ws.cell(r, c).value).startswith("=") for c in cols):
                break
            if name and str(name).strip():
                rows.append((str(name).strip(), {cols[c]: ws.cell(r, c).value for c in cols if num(ws.cell(r, c).value)}))
        prev["floors"][keys[0]] = dict(sheet=ws.title, a2=ws["A2"].value, rows=rows)
        prev["title"] = prev["title"] or ws["A1"].value
    if "Consolidated Details" not in wb.sheetnames:
        return prev
    ws = wb["Consolidated Details"]
    prev["title"] = ws["A1"].value or prev["title"]
    hr = next(r for r in range(1, 8) if str(ws.cell(r, 2).value).strip() == "Location")
    rows = {}
    for r in range(hr + 1, ws.max_row + 1):
        name = str(ws.cell(r, 2).value or "").strip()
        if name.upper().startswith("TOTAL"):
            break
        if name:
            rows[r] = name
    for r in range(r, ws.max_row + 1):
        if str(ws.cell(r, 2).value).strip().upper() == "SPARE":
            prev["spare"] = {c.column_letter: c.value for c in ws[r] if c.value is not None and c.column > 2}
    keyof = {r: (floor_keys(n) or [None])[0] for r, n in rows.items()}
    left = [r for r, k in keyof.items() if k is None]
    free = sorted(set(prev["floors"]) - set(keyof.values()))
    if len(left) == 1 and len(free) == 1:  # e.g. "SERVICE FLOOR" is the one floor sheet ("4TH FLOOR") left unpaired
        keyof[left[0]] = free[0]
    for r, n in rows.items():
        if keyof[r] is not None:
            prev["cons"][keyof[r]] = dict(name=n, row=r, vals={c.column_letter: c.value for c in ws[r][2:]
                                                              if c.value is not None and not str(c.value).startswith("=")})
    span = {}
    for m in ws.merged_cells.ranges:
        if m.min_col == 24 and m.min_row in rows:  # merged X cells = floors sharing one IDF
            span[m.min_row] = range(m.min_row, m.max_row + 1)
    for r in rows:
        if keyof[r] is not None and keyof[r] != 100 and str(ws.cell(r, 24).value or "").startswith("="):
            ks = frozenset(keyof[x] for x in span.get(r, [r]) if keyof.get(x) is not None)
            prev["groups"].append((ks, {c: ws[f"{c}{r}"].value for c in SIZING if num(ws[f"{c}{r}"].value)}))
    return prev


# ---------- workbook ----------

def switch_mix(n):
    """ports -> (24-port, 48-port) switches: fill 48s, a remainder of <=24 goes on a 24-port."""
    n48, rem = divmod(n, 48)
    return (0, n48 + 1) if rem > 24 else ((1 if rem else 0), n48)


def pick_rack(units):
    return next((c for c, u in RACKS if units + RACK_SPARE_U <= u), "AP")


def estimate_plates(cols):
    ports = sum(num(cols.get(c)) for c in "CDHIJ")
    return ports % 2, ports // 2


def merge_rows(fl, prev_rows, plates):
    """Drawing rooms + previous rows -> [[name, cols, note]]; manual columns carried by room name."""
    dc = {n: {ITEMS[i][1]: v for i, v in c.items() if v} for n, c in fl["rooms"].items()}
    ports = lambda cols: tuple(num(cols.get(c)) for c in "CDEHIJ")

    def plate(cols, why):
        if ports(cols) in plates:
            cols["N"], cols["O"] = plates[ports(cols)]
            return ""
        cols["N"], cols["O"] = estimate_plates(cols)
        return why

    match = collections.defaultdict(list)
    for n in dc:
        s, k = max(((score(n, pn), k) for k, (pn, _) in enumerate(prev_rows)), default=(0, None))
        if s >= 0.88:
            match[k].append(n)
    rows = []
    for k, (pn, pc) in enumerate(prev_rows):
        cols = {c: v for c, v in pc.items() if c not in DCOLS}
        note = ""
        if k in match:
            for n in match[k]:
                for c, v in dc[n].items():
                    cols[c] = cols.get(c, 0) + v
            if match[k] != [pn]:
                note = "matched drawing label " + " + ".join(match[k])
            if ports(cols) != ports(pc):
                note = "; ".join(filter(None, [note, plate(cols, "outlets changed, plates estimated")]))
        elif any(pc.get(c) for c in DCOLS):
            note = "no outlets placed in this room on the drawing; drawing columns cleared"
        rows.append([pn, cols, note])
    taken = {n for v in match.values() for n in v}
    new = [n for n in sorted(dc, key=lambda n: (n in fl["gnames"], n)) if n not in taken]
    for n in new:
        cols = dict(dc[n])
        rows.append([n, cols, "; ".join(filter(None, ["new room" if prev_rows else "", plate(cols, "plates estimated")]))])
    return rows


def style_row(ws, r, styles, height):
    for i, s in enumerate(styles, 1):
        ws.cell(r, i)._style = copy(s)
    ws.row_dimensions[r].height = height


def build(drawings, prev, out):
    wb = openpyxl.load_workbook(TEMPLATE)
    skel, cons = wb["FLOOR"], wb["Consolidated Details"]
    review = [["Floor", "Type", "Room / item", "Legend", "Plan", "Previous", "New", "Note"]]
    floors = {k: d for d in drawings for k in d["keys"]}
    prev = prev or dict(title=None, floors={}, cons={}, groups=[], spare={})
    title = prev["title"] or next((d["project"] for d in drawings if d["project"]), "")
    plates = collections.defaultdict(collections.Counter)
    for f in prev["floors"].values():
        for _, c in f["rows"]:
            if c.get("N") or c.get("O"):
                plates[tuple(num(c.get(x)) for x in "CDEHIJ")][(c.get("N"), c.get("O"))] += 1
    plates = {k: v.most_common(1)[0][0] for k, v in plates.items()}
    keys = sorted(set(floors) | set(prev["floors"]) | (set(prev["cons"]) - {100}))
    for d in drawings:
        pg = [n for n, _ in prev["floors"].get(d["keys"][0], {}).get("rows", []) if n.upper().startswith("GUEST ROOM")]
        if pg and d["gnames"] and len(pg) != len(d["gnames"]):
            review.append([floor_name(d["keys"][0]), "Room", "guest rooms", "", len(d["gnames"]), len(pg), len(d["gnames"]),
                           "guest room count changed; rooms renumbered 01..n clockwise"])
        elif pg and d["gnames"]:
            ren = dict(zip(d["gnames"], sorted(pg, key=lambda n: [int(x) for x in re.findall(r"\d+", n)])))
            d["rooms"] = {ren.get(n, n): c for n, c in d["rooms"].items()}
            d["anchors"] = {ren.get(n, n): p for n, p in d["anchors"].items()}
            d["gnames"] = [ren[n] for n in d["gnames"]]

    # floor sheets
    fst = {r: [copy(c._style) for c in skel[r]] for r in (6, 7)}
    fh = {r: skel.row_dimensions[r].height for r in (6, 7)}
    sums, rooms_out = {}, {}
    for k in keys:
        pf = prev["floors"].get(k)
        fl = floors.get(k)
        sh = wb.copy_worksheet(skel)
        sh.title = pf["sheet"] if pf else floor_name(k)
        sh["A1"], sh["A2"] = title, (pf and pf["a2"]) or (prev["cons"].get(k, {}).get("name")) or floor_name(k)
        sh.delete_rows(6, sh.max_row)
        if fl:
            rows = merge_rows(fl, pf["rows"] if pf else [], plates)
        else:
            rows = [[n, dict(c), ""] for n, c in (pf["rows"] if pf else [])]
            review.append([floor_name(k), "Carried", "", "", "", "", "", "no drawing: floor sheet and Consolidated row carried from previous matrix"])
        for i, (n, cols, note) in enumerate(rows):
            r = 6 + i
            style_row(sh, r, fst[6], fh[6])
            sh.cell(r, 1, i + 1)
            sh.cell(r, 2, n)
            for c, v in cols.items():
                if num(v):
                    sh[f"{c}{r}"] = v
            if note:
                review.append([floor_name(k), "Room", n, "", "", "", "", note])
        t = 6 + len(rows)
        style_row(sh, t, fst[7], fh[7])
        sh.cell(t, 2, "TOTAL")
        for c in "CDEFGHIJKLMNO":
            sh[f"{c}{t}"] = f"=SUM({c}6:{c}{t - 1})" if rows else 0
        sums[k] = {c: sum(num(cols.get(c)) for _, cols, _ in rows) for c in "CDEFGHIJKLMNO"}
        rooms_out[floor_name(k)] = [dict(name=n, cols={c: v for c, v in cols.items() if num(v)}, note=note) for n, cols, note in rows]

    # consolidated
    cst = {r: [copy(c._style) for c in cons[r]] for r in (4, 5, 6, 7)}
    ch = {r: cons.row_dimensions[r].height for r in (4, 5, 6, 7)}
    pat = {r: {c.column_letter: c.value for c in cons[r] if c.value is not None and c.column > 2} for r in (5, 6, 7)}
    for m in list(cons.merged_cells.ranges):
        if m.min_row >= 4:
            cons.unmerge_cells(str(m))
    cons.delete_rows(4, cons.max_row)
    cons["A1"] = title
    pos = {k: 4 + i for i, k in enumerate(keys)}
    for k in keys:
        r, pc, fl = pos[k], prev["cons"].get(k, {}), floors.get(k)
        style_row(cons, r, cst[4], ch[4])
        v = dict(pc.get("vals", {}))
        for c in SIZING:
            v.pop(c, None)
        if fl:
            for it, (_, _, col) in ITEMS.items():
                v[col] = fl["items"].get(it, 0)
            tel = fl["items"].get("Telephone", 0)
            v["O"] = num(v.get("O"))
            v["N"] = fl["bedside"] or 0
            v["M"] = max(0, tel - v["N"] - v["O"])
            for fc, cc in MANUAL.items():
                v[cc] = sums[k][fc]
        cons.cell(r, 1, r - 3)
        cons.cell(r, 2, pc.get("name") or (fl and len(fl["keys"]) == 1 and fl["title"]) or floor_name(k))
        for c, x in v.items():
            cons[f"{c}{r}"] = x
        for c in "HIJKMNOPQRSTUV":
            if cons[f"{c}{r}"].value is None:
                cons[f"{c}{r}"] = 0
        if fl:
            pv = pc.get("vals", {})
            for it, (_, _, col) in ITEMS.items():
                old = num(pv.get("M")) + num(pv.get("N")) + num(pv.get("O")) if it == "Telephone" else pv.get(col)
                new = fl["items"].get(it, 0)
                lg, pl = fl["legend"].get(it, ""), fl["plan"].get(it, "")
                if new or old:
                    review.append([floor_name(k), "Count", it, lg, pl, "" if old is None else old, new,
                                   "" if not pc or old == new else "changed from previous matrix"])
    for d in drawings:
        for f in d["flags"]:
            review.append([" & ".join(floor_name(k) for k in d["keys"]), "Drawing", "", "", "", "", "", f])

    # IDF groups: floors that shared one rack in the previous matrix stay together
    groups, i = [], 0
    while i < len(keys):
        g = next((ks for ks, _ in prev["groups"] if keys[i] in ks), frozenset([keys[i]]))
        members = [k for k in keys[i:i + len(g)] if k in g]
        members = members if len(members) == len(g) else [keys[i]]
        groups.append(members)
        i += len(members)
    auto = not prev["cons"]
    idfs = 0
    for n, g in enumerate(groups, 1):
        a, b = pos[g[0]], pos[g[-1]]
        if auto:
            cons[f"C{a}"] = f"IDF RACK {n}"
        f = {"X": f"=SUM(P{a}:S{b})", "Y": f"=SUM(H{a}:K{b})", "Z": f"=SUM(M{a}:O{b})", "AA": f"=X{a}+Y{a}",
             "AB": f"=ROUNDUP(Z{a}/24*2,0)", "AC": f"=ROUNDUP(AA{a}/24,0)", "AD": f"=AB{a}+AC{a}",
             "AE": f"=SUM(H{a}:I{b},K{a}:P{b})", "AF": f"=SUM(X{a}:Z{a})", "AG": f"=AE{a}", "AH": f"=SUM(Q{a}:S{b},J{a}:J{b})",
             "AL": f"=SUM(AS{a}:AV{a},AJ{a}:AK{a},AB{a}:AD{a})", "AX": f"=SUM(AS{a}:AV{a})"}
        for c, x in f.items():
            cons[f"{c}{a}"] = x
        if b > a:
            for c in MERGED:
                cons.merge_cells(f"{c}{a}:{c}{b}")
        if not any(cons[f"C{pos[k]}"].value for k in g):
            review.append([floor_name(g[0]), "Sizing", "IDF", "", "", "", "", "no IDF rack assigned: ports not in any rack/switch sizing"])
            continue
        idfs += 1
        s = lambda cols: sum(num(cons[f"{c}{pos[k]}"].value) for k in g for c in cols)
        X, Y, Z = s("PQRS"), s("HIJK"), s("MNO")
        AB, AC = math.ceil(Z / 24 * 2), math.ceil((X + Y) / 24)
        old = next((sz for ks, sz in prev["groups"] if ks == frozenset(g)), None)
        if old:  # keep IMPCE's equipment choice, only check it still fits
            sz = old
            cap = lambda a24, a48: 24 * num(sz.get(a24)) + 48 * num(sz.get(a48))
            for what, ports, a24, a48 in (("PoE", X, "AS", "AT"), ("non-PoE", Y, "AU", "AV")):
                if ports > cap(a24, a48):
                    m24, m48 = switch_mix(ports)
                    review.append([floor_name(g[0]), "Sizing", f"{what} switches", "", "", cap(a24, a48), ports,
                                   f"{ports} {what} ports exceed switch capacity {cap(a24, a48)}; rule suggests {m24}x24 + {m48}x48"])
        else:
            sz = {"AI": 2, "AJ": 1, "AW": 2}
            (sz["AS"], sz["AT"]), (sz["AU"], sz["AV"]) = switch_mix(X), switch_mix(Y)
        units = sum(num(sz.get(c)) for c in ("AS", "AT", "AU", "AV", "AJ", "AK")) + 2 * (AB + AC)
        rack = sum(u * num(sz.get(c)) for c, u in RACKS + [("AQ", 42)])
        if not old:
            sz[pick_rack(units)] = 1
        elif units + RACK_SPARE_U > rack:
            review.append([floor_name(g[0]), "Sizing", "rack", "", "", f"{rack}U", f"{units}U",
                           f"{units}U of equipment + {RACK_SPARE_U}U spare exceeds the {rack}U rack; rule suggests {dict(RACKS)[pick_rack(units)]}U"])
        for c, x in sz.items():
            cons[f"{c}{a}"] = x

    # server room, totals
    last = 3 + len(keys)
    r = last + 1
    style_row(cons, r, cst[4], ch[4])
    ps = prev["cons"].get(100, {})
    cons.cell(r, 1, r - 3)
    cons.cell(r, 2, ps.get("name", "SERVER ROOM"))
    for c, x in ps.get("vals", {}).items():
        cons[f"{c}{r}"] = x
    need = math.ceil(12 * idfs / 48)
    if not ps:
        cons[f"AK{r}"] = need
        review.append(["SERVER ROOM", "Sizing", "racks", "", "", "", "", "server room racks not sized: fill AP/AQ"])
    elif num(ps["vals"].get("AK")) < need:
        review.append(["SERVER ROOM", "Sizing", "48-port LIU", "", "", ps["vals"].get("AK"), need, f"{idfs} IDFs x 12 fibres need {need} LIU"])
    cons[f"AI{r}"], cons[f"AW{r}"] = f"=SUM(AI4:AI{last})", f"=SUM(AW4:AW{last})"
    t = r + 1
    spare = prev["spare"] or pat[6]
    for j, (row, p) in enumerate(((t, pat[5]), (t + 1, spare), (t + 2, pat[7]))):
        style_row(cons, row, cst[5 + j], ch[5 + j])
    cons.cell(t, 2, "TOTAL")
    cons.cell(t + 1, 2, "SPARE")
    cons.cell(t + 2, 2, "GRAND TOTAL : -")
    for c in pat[5]:
        cons[f"{c}{t}"] = f"=SUM({c}4:{c}{t - 1})"
    for c, x in spare.items():
        cons[f"{c}{t + 1}"] = f"={c}{t}*10%" if str(x).startswith("=") else x
    for c in pat[7]:
        cons[f"{c}{t + 2}"] = f"=ROUNDUP({c}{t}+{c}{t + 1},0)"

    # review sheet
    wb.remove(skel)
    rs = wb.create_sheet("Tally Review")
    rs.append(["Drawing", "Title", "Drawing no.", "Rev", "Floors"])
    for d in drawings:
        rs.append([os.path.basename(d["path"]), d["title"], d["dwg"], d["rev"], ", ".join(floor_name(k) for k in d["keys"])])
    rs.append([])
    for row in review:
        rs.append(row)
    for row in (1, len(drawings) + 3):
        for c in rs[row]:
            c.font = Font(bold=True)
    for col, w in zip("ABCDEFGH", (34, 26, 30, 9, 12, 9, 9, 90)):
        rs.column_dimensions[col].width = w
    rs.auto_filter.ref = f"A{len(drawings) + 3}:H{rs.max_row}"
    wb.save(out)
    return review, [floor_name(k) for k in keys], rooms_out


def review_pdf(drawings, out):
    colors = {"Data": (0, 0, 1), "Telephone": (0, 0.6, 0), "Indoor WiFi": (1, 0.5, 0), "Outdoor WiFi": (1, 0, 0),
              "In-Room WiFi": (0.6, 0, 0.8), "IPTV": (0, 0.6, 0.6), "Digital Signage": (0.8, 0, 0.4)}
    doc = fitz.open()
    for d in drawings:
        src = fitz.open(d["path"])
        page = src[0]
        dm = page.derotation_matrix
        sh = page.new_shape()  # one commit per page: per-call drawing re-wraps these very heavy pages each time
        for x, y, tx, ty, it in d["links"]:
            sh.draw_line(fitz.Point(x, y) * dm, fitz.Point(tx, ty) * dm)
            sh.draw_circle(fitz.Point(x, y) * dm, 3)
            sh.finish(color=colors.get(it, (0, 0, 0)), width=1.5)
        for n, (x, y) in d["anchors"].items():
            sh.insert_text(fitz.Point(x + 4, y - 4) * dm, n.replace("GUEST ROOM NO. ", "#"), fontsize=11,
                           color=(0.85, 0, 0.85), rotate=page.rotation)
        sh.commit()
        doc.insert_pdf(src)
    doc.save(out)


def run(pdfdir, out, previous=None, progress=None):
    """Build OUT and OUT_review.pdf; progress(step, total, message) is called as work proceeds."""
    if previous and os.path.abspath(previous) == os.path.abspath(out):
        raise SystemExit("refusing to overwrite the previous matrix; pick a new output file")
    say = progress or (lambda i, n, m: None)
    paths = sorted(glob.glob(os.path.join(pdfdir, "**", "*.pdf"), recursive=True))
    total = len(paths) + 2
    drawings, errors = [], []
    for i, p in enumerate(paths):
        say(i, total, f"Reading {os.path.basename(p)}")
        try:
            drawings.append(read_drawing(p))
        except Exception as e:  # one bad sheet shouldn't sink the rest; it is reported
            errors.append(f"{os.path.basename(p)}: {e}")
    if not drawings:
        raise SystemExit("no readable drawings" + (": " + "; ".join(errors) if errors else " (no PDFs found)"))
    for d in drawings:
        d["flags"] = [f"{os.path.basename(d['path'])}: {f}" for f in d["flags"]]
    drawings[0]["flags"] += [f"SKIPPED {e}" for e in errors]
    say(len(paths), total, "Building the workbook")
    review, floors, rooms = build(drawings, read_previous(previous) if previous else None, out)
    pdf = os.path.splitext(out)[0] + "_review.pdf"
    say(len(paths) + 1, total, "Drawing the review PDF")
    review_pdf(drawings, pdf)
    say(total, total, "Done")
    return dict(out=out, pdf=pdf, review=review, skipped=errors, floors=floors, rooms=rooms,
                project=next((d["project"] for d in drawings if d["project"]), ""),
                drawings=[dict(file=os.path.basename(d["path"]), title=d["title"], dwg=d["dwg"], rev=d["rev"],
                               floors=[floor_name(k) for k in d["keys"]]) for d in drawings])


# ---------- revision diff (F11) ----------

def cells(path):
    wb = openpyxl.load_workbook(path)
    out = {}
    for ws in wb:
        if ws.title == "Tally Review":
            continue
        hr = next((r for r in range(1, 8) if any(str(c.value).strip() in ("Data", "Location") for c in ws[r])), None)
        if not hr:
            continue
        nc = name_col(ws, hr)
        hdr = {c.column: " ".join(str(c.value).split()) for c in ws[hr] if c.value and c.column > nc}
        seen = collections.Counter()
        for r in range(hr + 1, ws.max_row + 1):
            name = " ".join(str(ws.cell(r, nc).value or "").split())
            if not name or name.upper().startswith(("TOTAL", "SPARE", "GRAND")):
                continue
            seen[name] += 1
            key = name if seen[name] == 1 else f"{name} #{seen[name]}"
            for c, h in hdr.items():
                v = ws.cell(r, c).value
                if v not in (None, 0, "") and not str(v).startswith("="):
                    out[(ws.title, key, h)] = v
    return out


def diff(old, new):
    a, b = cells(old), cells(new)
    rows = lambda t: {(s, n) for s, n, _ in t}
    ra, rb = rows(a), rows(b)
    for s, n in sorted(rb - ra):
        print(f"+ {s} / {n}")
    for s, n in sorted(ra - rb):
        print(f"- {s} / {n}")
    for k in sorted(set(a) | set(b)):
        if (k[0], k[1]) in ra & rb and a.get(k) != b.get(k):
            print(f"~ {k[0]} / {k[1]} / {k[2]}: {a.get(k, '')} -> {b.get(k, '')}")


if __name__ == "__main__":
    a = sys.argv[1:]
    if a and a[0] == "diff" and len(a) == 3:
        diff(a[1], a[2])
    elif len(a) in (2, 4) and (len(a) == 2 or a[2] == "--previous"):
        r = run(a[0], a[1], a[3] if len(a) == 4 else None, lambda i, n, m: print(f"[{i}/{n}] {m}"))
        print(f"wrote {r['out']} ({len(r['review']) - 1} review rows) and {r['pdf']}")
        for e in r["skipped"]:
            print("SKIPPED", e)
    else:
        print(__doc__)
