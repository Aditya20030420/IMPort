"""Tally IMPCE ICT-layout drawings into the passive port-matrix workbook.

    python tally.py DRAWINGS_DIR OUT.xlsx [--previous OLD.xlsx]   build matrix + OUT_review.pdf
    python tally.py diff OLD.xlsx NEW.xlsx                         what changed between two matrices
    python app.py                                                  the same, in a browser UI

Per drawing: floor(s) from the title block, legend rows (description -> qty), each plan
symbol matched to its legend row by tag text + colour (symbols with no tag, like co-ax, by their
drawn shape), symbols assigned to rooms (nearest
room label; guest rooms clustered around their bedside phone). The workbook is built from
template.xlsx (IMPCE format). Counts come from the drawing only (the legend's quantities are never used); manual
columns (CCTV, panic, ACS, plates, risers, racks, switches) are carried from --previous by
floor and room name. Anything uncertain is listed in the "Tally Review" sheet, and
OUT_review.pdf draws every symbol -> room link so the assignment can be checked by eye.
"""
import collections, difflib, glob, importlib, json, logging, math, os, pickle, re, subprocess, sys, tempfile, time
from copy import copy

import numpy as np, pymupdf as fitz


class _Lazy:
    """A module imported on first use. openpyxl and scipy take about four seconds to import and are not needed to show
    IMPort's window, so they load in the background (preload) while the window opens."""
    def __init__(self, name):
        self._name = name

    def __getattr__(self, attr):
        return getattr(importlib.import_module(self._name), attr)


openpyxl = _Lazy("openpyxl")


def linear_sum_assignment(*a, **k):
    from scipy.optimize import linear_sum_assignment as f
    return f(*a, **k)


def cKDTree(*a, **k):
    from scipy.spatial import cKDTree as c
    return c(*a, **k)


def preload():
    """Import the slow libraries now, so the first drawing doesn't wait for them."""
    import openpyxl.styles, scipy.optimize, scipy.spatial  # noqa: F401

TEMPLATE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "template.xlsx")
TAGS = {"D": "Data", "TEL": "Telephone", "WIFI": "Indoor WiFi", "DS": "Digital Signage", "IPTV": "IPTV", "WAP": "In-Room WiFi"}
# item -> (legend keywords, floor-sheet col, consolidated col); first keyword hit wins, so specific ones go first
ITEMS = {
    "In-Room WiFi": (("in-room", "inroom", "in room"), "E", "P"),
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
                   r"|FROM .*|FHC|ADD|.*PARTITION)$")
DIMS = re.compile(r"\d+(\.\d*)?\s*SQ\.?\s*(MTR|MT|M|FT)\.?|\bSQ\.?\s*(MTR|MT|M|FT)\b\.?|\d+(\.\d+)?\s*SQFT\.?"
                  r"|\d+\s*[Xx]\s*\d+(\s*MM)?|\(.*?\)|\(.*$|\d+\s*MM\b\.?|\bMM\b|\bWIDE\b|\bX\b"
                  r"|\d+(\.\d+)?\s*(R\.?\s*)?MT\b\.?|\bMT\b|\d+\s*PAX\b\.?|\bPAX\b|\s-\s*$", re.I)
ROOMWORD = re.compile(r"\b(CORRIDOR|LOBBY|LOBY|ROOM|OFFICE|STORE|HALL|AREA|KITCHEN|TOILETS?|WASHROOM|STAIRCASE|STAIRS"
                      r"|RECEPTION|RESTAURANT|BAR|CAFE|GYM|SPA|POOL|TERRACE|MANAGER|DESK|PANTRY|LAUNDRY)\b")
FURNITURE = re.compile(r"\b(TABLE|BED(?!\s*-?\s*ROOM)|SOFA|WARDROBE|MACHINE|SAFE|RACK|SHELVES|SHELF|RUG|LEDGE|CHAIR|CUPBOARD|STORAGE"
                       r"|WINDOW|PANEL|MIRROR|CUBICLE|BENCH|NICHE|VANITY|WC|SHOWER|BATHTUB|TV|MINI ?BAR|PLANTER|BOX"
                       r"|WALL|STOOL|CABINET|SINK)\b")
def safe_cell(v):
    """Text from a drawing or from someone else's file, made safe to write into Excel. A cell that starts with = + - or @ is
    run as a formula when Excel opens the file, so a room named '=HYPERLINK(...)' on a drawing could do real harm. Those get
    a leading apostrophe, which turns them into plain text; control characters are dropped."""
    t = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", str(v if v is not None else ""))
    return "'" + t if t[:1] in ("=", "+", "-", "@", "\t", "\r") else t


Sym = collections.namedtuple("Sym", "tag item x y size")
BATH = "Bathroom telephone"


# ---------- drawings ----------

def holds(c, r):  # rectangle r lies inside rectangle c (plain arithmetic: PyMuPDF's own Rect.contains is ~100x slower, and this runs a million times)
    return c.x0 <= r.x0 and c.y0 <= r.y0 and r.x1 <= c.x1 and r.y1 <= c.y1


def has(R, x, y):
    return R.x0 <= x <= R.x1 and R.y0 <= y <= R.y1


def gray(c):
    r, g, b = c >> 16 & 255, c >> 8 & 255, c & 255
    return r == g == b and 0 < r < 255  # architect's layers are grey; ICT symbols are black or coloured


def floor_keys(s):
    """'6TH & 7TH GUEST FLOOR' -> [6, 7]. Basement n -> -n, ground 0, terrace 99, server room 100.
    Also reads the usual abbreviations (GF, FF, SF, TF) and file names written with underscores."""
    s = s.upper().replace("_", " ")  # "_" counts as a letter to the word-boundary test, so BLOCK_FF_ICT would hide the FF
    for word, k in (("SERVER", 100), ("TERRACE", 99), ("GROUND", 0)):
        if word in s:
            return [k]
    b = re.search(r"BASEMENT\s*0?(\d+)", s)
    if b:
        return [-int(b.group(1))]
    k = [int(n) for n in re.findall(r"\b(\d+)\s*(?:ST|ND|RD|TH)\b", s)]
    k += [ORD.index(w[:3]) + 1 for w in re.findall(r"\b(FIRST|SECO?U?ND|THIRD|FOU?R?TH|FIFTH|SIXTH|SEVENTH|EIGHTH|NINTH|TENTH)\b", s)]
    k += [{"GF": 0, "FF": 1, "SF": 2, "TF": 3}[w] for w in re.findall(r"\b(GF|FF|SF|TF)\b", s)]
    k += [int(n) for n in re.findall(r"\bLEVEL\s*0?(\d{1,2})\b", s)]  # "LEVEL 3 ICT" (not "LVL +127.00M", which is a height)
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
    if "description" not in hdr:
        raise ValueError("couldn't find the legend table (it needs a Description column)")
    d, q = hdr["description"], hdr.get("qty")
    xs = hdr.get("symbol", hdr.get("sym", fitz.Rect(d.x0 - 330, 0, 0, 0))).x0 - 20
    right = q.x0 - 5 if q else d.x1 + 150  # the description column ends at the Qty column, or a little past its heading
    nums, last = [], d.y1
    if q:
        for r, w in sorted(((r, w) for r, w in words if re.fullmatch(r"\d{1,3}", w) and abs(r.x0 - q.x0) < 40 and r.y0 > d.y1),
                           key=lambda t: t[0].y0):
            if r.y0 - last > 250:  # past the bottom of the table
                break
            nums.append((r, int(w)))
            last = r.y1
    else:  # no Qty column: every line of the Description column is a row, and the drawing is the only source of counts
        for r, w in sorted(((r, w) for r, w in words if r.y0 > d.y1 and d.x0 - 30 <= r.x0 < right), key=lambda t: t[0].y0):
            if nums and abs((r.y0 + r.y1) / 2 - (nums[-1][0].y0 + nums[-1][0].y1) / 2) < 8:
                nums[-1] = (nums[-1][0] | r, None)
            elif r.y0 - last > 90:  # past the bottom of the table
                break
            else:
                nums.append((fitz.Rect(r), None))
            last = nums[-1][0].y1
    ys = [(r.y0 + r.y1) / 2 for r, _ in nums]
    rows = []
    for i, (r, n) in enumerate(nums):
        top = (ys[i - 1] + ys[i]) / 2 if i else d.y1
        bot = (ys[i] + ys[i + 1]) / 2 if i + 1 < len(ys) else ys[i] + (ys[i] - top)
        inband = lambda rr: top <= (rr.y0 + rr.y1) / 2 < bot
        desc = " ".join(w for rr, w in sorted(words, key=lambda t: (round(t[0].y0), t[0].x0))
                        if inband(rr) and (d.x0 - 10 if q else d.x0 - 30) <= rr.x0 < right)
        if not desc:
            continue
        sig = next(((t, c) for t, rr, _, c in spans if t in TAGS and inband(rr) and xs <= rr.x0 < d.x0), None)
        item = next((it for it, (keys, _, _) in ITEMS.items() if any(k in desc.lower() for k in keys)), None)
        # "BATH - TELEPHONE 8" is counted on its own (Consolidated "Telephone for Bathroom"), not with the bedside phones
        bath = bool(re.search(r"\bbath", desc, re.I) and re.search(r"phone|tel\b", desc, re.I))
        rows.append(dict(desc=desc, qty=n, item=None if bath else item, sig=sig, cell=fitz.Rect(xs, top, d.x0 - 5, bot), bath=bath))
    box = fitz.Rect(xs, d.y0 - 150, q.x1 + 40 if q else right + 20, bot if nums else d.y1 + 50)
    return rows, box


# ---------- symbol shapes ----------
# Symbols with no text tag (co-ax) are found by their drawn shape: every copy of a CAD block is the legend's set
# of vector pieces at some scale and rotation. Outlines are matched piece by piece. Fills, and outlines drawn in
# many little pieces (shading), are cut up differently in every copy, so those are matched by total amount.

def colour(c):
    return None if c is None else tuple(round(v, 2) for v in c)


def piece(p):
    """vector path -> (colour key, item types, length, centre x, centre y)"""
    pts, L = [], 0.0
    for it in p["items"]:
        if it[0] == "l":
            pts += it[1:3]; L += math.dist(it[1], it[2])
        elif it[0] == "c":
            pts += [it[1], it[4]]; L += math.dist(it[1], it[2]) + math.dist(it[2], it[3]) + math.dist(it[3], it[4])
        elif it[0] == "re":
            x0, y0, x1, y1 = it[1][:4]; pts += [(x0, y0), (x1, y1), (x0, y1), (x1, y0)]; L += 2 * (abs(x1 - x0) + abs(y1 - y0))
        elif it[0] == "qu":
            q = it[1]; pts += list(q); L += math.dist(q[0], q[1]) + math.dist(q[1], q[3]) + math.dist(q[3], q[2]) + math.dist(q[2], q[0])
    if pts:
        return (colour(p.get("color")), colour(p.get("fill"))), "".join(it[0] for it in p["items"]), L, \
            sum(q[0] for q in pts) / len(pts), sum(q[1] for q in pts) / len(pts)


class Pieces:
    """plan pieces, looked up by position: outlines by (colour, item types), any piece by colour"""
    def __init__(self, pieces):
        self.src = {"ct": collections.defaultdict(list), "c": collections.defaultdict(list)}
        for f in pieces:
            if f[0][1] is None:
                self.src["ct"][f[0], f[1]].append(f)
            self.src["c"][f[0]].append(f)
        self.trees = {}

    def get(self, kind, key):
        if (kind, key) not in self.trees:
            v = self.src[kind].get(key, [])
            self.trees[kind, key] = (cKDTree(np.array([f[3:5] for f in v])) if v else None, v)
        return self.trees[kind, key]


def find_shape(tmpl, rad, ix, skip):
    """[(x, y, scale)] for each copy on the plan of the legend symbol made of pieces tmpl (rad: its half size)"""
    n = collections.Counter(t[0] for t in tmpl)
    many = {k for k, c in n.items() if k[1] is None and c >= 10}
    if not any(t[0][1] is None and t[0] not in many for t in tmpl):
        many = set()  # nothing else to anchor on: match those outlines piece by piece after all
    shade = lambda t: t[0][1] is not None or t[0] in many
    fills = collections.defaultdict(float)
    for t in tmpl:
        if shade(t):
            fills[t[0]] += t[2]
    lines = [t for t in tmpl if not shade(t)]
    lines = [t for t in lines if t[2] >= 0.03 * sum(t[2] for t in lines)]
    have = [t for t in lines if ix.get("ct", t[:2])[0] is not None]
    if (len(lines) < 2 and not (lines and fills)) or len(have) < 0.85 * len(lines):
        return []  # a lone box or line is everywhere on a plan, so it isn't distinctive enough
    cx, cy = sum(t[3] for t in tmpl) / len(tmpl), sum(t[4] for t in tmpl) / len(tmpl)
    # anchor on the template's rarest outline; its farthest outline fixes rotation and mirroring
    a = min(have, key=lambda t: (len(ix.get("ct", t[:2])[1]), -t[2]))
    far = [t for t in have if math.dist(t[3:5], a[3:5]) > 0.15 * rad]
    b = max(far, key=lambda t: math.dist(t[3:5], a[3:5])) if far else None
    hits, used = [], set()
    for fa in ix.get("ct", a[:2])[1]:
        s, (x, y) = fa[2] / a[2], fa[3:5]
        if id(fa) in used or skip(x, y):
            continue
        tol = 0.08 * rad * s + 0.1
        rots = [(0.0, 1)]  # all outlines share one centre (circles): rotation doesn't matter
        if b:
            dab = math.dist(a[3:5], b[3:5]) * s
            tb, vb = ix.get("ct", b[:2])
            rots = [(math.atan2(fb[4] - y, fb[3] - x) - math.atan2((b[4] - a[4]) * m, b[3] - a[3]), m)
                    for fb in (vb[j] for j in tb.query_ball_point((x, y), dab + tol))
                    if abs(fb[2] - b[2] * s) <= 0.12 * b[2] * s + 0.05 and abs(math.dist((x, y), fb[3:5]) - dab) <= tol
                    for m in (1, -1)]
        best = None
        for th, m in rots:
            cs, sn = math.cos(th), math.sin(th)
            place = lambda tx, ty: (x + (cs * (tx - a[3]) - sn * (ty - a[4]) * m) * s, y + (sn * (tx - a[3]) + cs * (ty - a[4]) * m) * s)
            got = []
            for t in lines:
                tr, v = ix.get("ct", t[:2])
                f = next((v[j] for j in (tr.query_ball_point(place(*t[3:5]), tol) if tr else [])
                          if abs(v[j][2] - t[2] * s) <= 0.12 * t[2] * s + 0.05 and id(v[j]) not in used
                          and all(v[j] is not g for g in got)), None)
                if f:
                    got.append(f)
            if len(got) < 0.85 * len(lines):
                continue
            px, py = place(cx, cy)
            amounts = []
            for k in fills:
                tr, v = ix.get("c", k)
                amounts.append(sum(v[j][2] for j in tr.query_ball_point((px, py), rad * s + tol)) if tr else 0)
            if all(0.6 * w * s <= g <= 1.8 * w * s + 0.2 for w, g in zip(fills.values(), amounts)) and \
                    (best is None or len(got) > len(best[0])):
                best = (got, s, px, py)
        if best:
            used.update(map(id, best[0])); used.add(id(fa))
            hits.append((best[2], best[3], round(best[1], 2)))
    return hits


def shape_syms(paths, M, rows, skip):
    """Sym for every copy on the plan of these legend rows' symbols (skip(point) drops the legend and title block)"""
    raw = [p for p in paths
           if not (p.get("fill") is None and p.get("color") and len({round(v, 2) for v in p["color"]}) == 1
                   and 0.02 < p["color"][0] < 0.98)]  # grey outlines are the architect's drawing
    tmpls = [[] for _ in rows]
    for p in raw:
        r = fitz.Rect(p["rect"]) * M
        for t, row in zip(tmpls, rows):
            if holds(row["cell"], r):
                t.append(p)
    keys = {(colour(p.get("color")), colour(p.get("fill"))) for t in tmpls for p in t}
    ix = Pieces(f for f in (piece(p) for p in raw if (colour(p.get("color")), colour(p.get("fill"))) in keys) if f)
    out = []
    for t, row in zip(tmpls, rows):
        if not t:
            continue
        r = fitz.Rect(t[0]["rect"])
        for p in t[1:]:
            r |= p["rect"]
        for x, y, s in find_shape([f for f in map(piece, t) if f], max(r.width, r.height) / 2, ix,
                                  lambda x, y: skip(fitz.Point(x, y) * M)):
            pt = fitz.Point(x, y) * M
            out.append(Sym(row["sig"][0] if row["sig"] else "", row["item"], pt.x, pt.y, s))
    return out


WALLISH = re.compile(r"wall|door|glaz|glass|window|winw|^win$|\bcols?\b|partition", re.I)
WALLSKIP = re.compile(r"panel|patt|low|finish|text|tag|dim|symb", re.I)


class Walls:
    """Wall lines from the architect's wall layers, so an outlet isn't given to the room on the other side of a wall."""
    G = 25.0  # grid cell, pt

    def __init__(self, paths, M):
        segs = []
        for p in paths:
            layer = (p.get("layer") or "").rsplit("$", 1)[-1]  # nested CAD blocks: "BLOCK$0$I-(Hatch) Wall"
            if not WALLISH.search(layer) or WALLSKIP.search(layer) or (re.search("hatch", layer, re.I) and not re.search("wall", layer, re.I)):
                continue  # a hatch layer is not a wall, but "I-(Hatch) Wall" is
            for it in p["items"]:
                if it[0] == "l":
                    segs.append((*it[1], *it[2]))
                elif it[0] == "c":
                    segs.append((*it[1], *it[4]))
                elif it[0] in ("re", "qu"):
                    if it[0] == "re":
                        x0, y0, x1, y1 = it[1][:4]
                        q = [(x0, y0), (x1, y0), (x1, y1), (x0, y1)]
                    else:
                        q = [it[1][0], it[1][1], it[1][3], it[1][2]]
                    segs += [(*q[i], *q[(i + 1) % 4]) for i in range(4)]
        a = np.array(segs, dtype=float).reshape(-1, 4)
        x0, y0 = M.a * a[:, 0] + M.c * a[:, 1] + M.e, M.b * a[:, 0] + M.d * a[:, 1] + M.f
        x1, y1 = M.a * a[:, 2] + M.c * a[:, 3] + M.e, M.b * a[:, 2] + M.d * a[:, 3] + M.f
        self.seg = np.stack([x0, y0, x1, y1], axis=1)
        self.cells = collections.defaultdict(list)
        g = self.G
        for i, (ax, ay, bx, by) in enumerate(self.seg):
            for cx in range(int(min(ax, bx) // g), int(max(ax, bx) // g) + 1):
                for cy in range(int(min(ay, by) // g), int(max(ay, by) // g) + 1):
                    self.cells[cx, cy].append(i)

    def __len__(self):
        return len(self.seg)

    def crossed(self, px, py, qx, qy, skip=5.0):
        """walls crossed going from the outlet P to the label Q, ignoring the wall the outlet is mounted on"""
        L, g = math.hypot(qx - px, qy - py), self.G
        cand = set()
        for k in range(int(L / (g / 2)) + 2):
            t = min(k * g / 2 / L, 1) if L else 0
            cx, cy = int((px + t * (qx - px)) // g), int((py + t * (qy - py)) // g)
            for dx in (-1, 0, 1):
                for dy in (-1, 0, 1):
                    cand.update(self.cells.get((cx + dx, cy + dy), ()))
        if not cand or not L:
            return 0
        a = self.seg[list(cand)]
        rx, ry, sx, sy = qx - px, qy - py, a[:, 2] - a[:, 0], a[:, 3] - a[:, 1]
        den = rx * sy - ry * sx
        with np.errstate(divide="ignore", invalid="ignore"):
            t = ((a[:, 0] - px) * sy - (a[:, 1] - py) * sx) / den
            u = ((a[:, 0] - px) * ry - (a[:, 1] - py) * rx) / den
        d = np.sort(t[(den != 0) & (u >= 0) & (u <= 1) & (t * L > skip) & (t < 1)] * L)
        return int(len(d) and 1 + np.count_nonzero(np.diff(d) > 4))  # a wall's two faces and hatching count once


def room_labels(lines, known=()):
    """Stack grey text lines into room labels. Area-tagged (SQM) labels are rooms, furniture words are not,
    room words are; anything else must be near the font size of the area-tagged room names. Text that names a
    room of this floor in the current matrix (known) is a room whatever its size (MAITRE DE, COLD FOOD)."""
    # close in full, not just word by word: a lone "OFFICE" or "ROOM" doesn't name BACK OFFICE
    is_known = lambda n: any(difflib.SequenceMatcher(None, norm(n), norm(k)).ratio() >= 0.75 and score(n, k) >= 0.88
                             for k in known)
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
    out, named = [], []
    for ts, r, _ in groups:
        area = any(re.search(r"SQ\.?\s*M", t, re.I) for t, _ in ts)
        keep = [(t, z) for t, z in ts if not NOISE.match(t.strip().upper()) and re.search(r"[A-Za-z]", DIMS.sub(" ", t))]
        name = re.sub(r"\s+", " ", DIMS.sub(" ", " ".join(t for t, _ in keep))).strip(" -.:,").upper()
        name = safe_cell(re.sub(r"(\d)M$", lambda m: m.group(1) + "M²", name))  # the small raised 2 of "4M²" is too small to be read as text
        if keep and is_known(name):
            named.append((name, r, max(z for _, z in keep), area))
        elif re.search(r"[A-Z]{3}", name) and len(name.split()) <= 7:  # longer is a drawing note, not a room
            out.append((name, r, max(z for _, z in keep), area))
    sizes = sorted(o[2] for o in out if o[3]) or [max((o[2] for o in out), default=0)]
    thr = 0.8 * sizes[len(sizes) // 2]
    out = named + [o for o in out if o[3] or (not FURNITURE.search(o[0]) and (ROOMWORD.search(o[0]) or ROOMISH.search(o[0]) or o[2] >= thr))]
    # one name written twice (FRONT DESK, FRONT DESK) is two rooms when the matrix numbers them (FRONT DESK 01, 02)
    # ponytail: numbered in reading order (top to bottom, left to right), which may not be the matrix's order
    for n, c in collections.Counter(o[0] for o in out).items():
        if c > 1 and any(score(f"{n} 01", k) >= 0.88 for k in known):
            same = sorted((o for o in out if o[0] == n), key=lambda o: (round(o[1].y0 / 20), o[1].x0))
            out = [o for o in out if o[0] != n] + [(f"{n} {i:02d}", *o[1:]) for i, o in enumerate(same, 1)]
    return out


BLACKROOM = re.compile(r"\b(LOBBY|LOBY|ROOM|OFFICE|STORE|HALL|AREA|KITCHEN|TOILETS?|WASHROOM|STAIRCASE|LIFT|SHAFT|DUCT|CORRIDOR|PASSAGE"
                       r"|OUTDOOR|GARDEN|LAWN|TERRACE|BALCONY|GYM|SPA|POOL|PANTRY|LAUNDRY|FOYER|RECEPTION)\b")
ROOMISH = re.compile(r"ROOM|TOILET|\bWC\b|GYM|STORE|PANTRY|LOBBY|LOBY|CORRIDOR|PASSAGE|KITCHEN|YOGA|OUTDOOR|LAWN|AREA|OFFICE|HALL|FOYER|PATHWAY|REFUGE"
                     r"|STAIR|LIFT|SHAFT|DUCT|ELE\.|ELEC|BALCONY|TERRACE|FOOD (PREP|COURT|STORE|HALL)|SPA\b|POOL|DECK|SALON|RESTAURANT|BAR\b|LOUNGE"
                     r"|CAFE|RECEPTION|CABIN|MEETING|BANQUET|BOH|LAUNDRY|MDB|UPS\b|SERVER|CONTROL|DINING|BUFFET|ENTRY|PORCH|COURT|GARDEN|PARKING|RAMP"
                     r"|CLINIC|SHOP|ATRIUM|VOID|BEDROOM|LIVING|DRESS", re.I)
NOTLABEL = re.compile(r"\d{3,}\s*[Xx]\s*\d{2,}|SQ|LVL|LEVEL|SCALE|PLAN|LAYOUT|NOTE|DRAWING|TITLE|CLIENT|ARCHITECT|CONSULTANT|\bKG\b|KEY|LEGEND|SYMBOL|LINTEL|CONSOLE", re.I)
BLACKSKIP = re.compile(r"GUEST ROOM|\bKG\b|\d{3,}\s*[Xx]\s*\d{3,}|\bNOTE\b|\bFOR\b|\bMEP\b|\bABOVE\b|\bBELOW\b")  # guest rooms have their own logic
# a Wi-Fi point, TV or sign is never inside a toilet, and no outlet is in a stair, lift or shaft; an outdoor one is only in an outdoor area
WET = re.compile(r"TOILET|WC$|WC |WASH ?ROOM|LAVATOR|ELE(C|CTRIC|CTRICAL)?\.? ?ROOM|ELECTRIC", re.I)  # no Wi-Fi, TV or sign in a toilet or an electrical room
SHAFT = re.compile(r"STAIR|SHAFT|DUCT|LIFT(?!\s*LOB)", re.I)  # no outlet of any kind is counted in these (a lift lobby is a room)
OUTDOORS = re.compile(r"TERRACE|GARDEN|LAWN|DECK|BALCON|OUTDOOR|PARKING|DRIVE ?WAY|GREEN|OPEN|COURT|POOL|PLAZA|ENTRANCE|PORCH|PATIO|LANDSCAPE|PODIUM|ROOF|LAKE|PATH", re.I)
WALL_COST = 75  # pt added per wall between an outlet and a room name; ponytail: calibration knob
FAR_FRAC = 0.20  # an outlet farther than this share of the sheet from every room name is in none of them; calibration knob


def skey(s):  # identity of a symbol: where it is and what it is
    return (round(s.x, 1), round(s.y, 1), s.item)


def pick_room(s, pool, walls):
    """-> (name, label rect, how sure, the other name that was as likely or None).
    Looks the way a person does: which room names can this outlet see without a wall in between, and which of those is nearest.
    clear = one name reachable and no other name close; unsure = two names equally likely; weak = a wall is in the way."""
    cand = []
    for n, r, _, _ in sorted(pool, key=lambda l: math.hypot((l[1].x0 + l[1].x1) / 2 - s.x, (l[1].y0 + l[1].y1) / 2 - s.y))[:25]:
        cx, cy = (r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2
        cand.append((walls.crossed(s.x, s.y, cx, cy) if walls else 0, math.hypot(cx - s.x, cy - s.y), n, r))
    cand.sort(key=lambda t: (t[0], t[1]))
    c0, d0, n0, r0 = cand[0]
    rival = next((t for t in cand[1:] if t[2] != n0 and t[0] == 0), None)
    if not walls:
        how = "weak"                                           # no wall lines in this drawing: nothing says which side of a wall
    elif c0 == 0 and (rival is None or rival[1] > 1.6 * d0):
        how = "clear"
    elif c0 == 0:
        how = "unsure"
    else:
        how = "weak"
    return n0, r0, how, (rival[2] if rival and how != "clear" else None)


BEDROOM = re.compile(r"BED ?-?ROOM|BEDROOM|MASTER|SUITE", re.I)
SET_LINK = 32.0  # pt: the Wi-Fi, IPTV and co-ax of one TV point sit this close (back-to-back TV points in two rooms are farther apart)


def villa_like(syms, labels, glabels):
    """A villa or a small suite: only a few bedside phones, no 'GUEST ROOM-n' numbering, and the drawing names its own bedrooms
    (BED ROOM-1, MASTER BEDROOM). Its rooms then come from those names, not from numbering the phones."""
    phones = sum(1 for x in syms if x.item == "Telephone")
    beds = {l[0] for l in labels if BEDROOM.search(l[0])}
    return not glabels and len(beds) >= 2 and 0 < phones <= 8


def tv_sets(syms):
    """The in-room Wi-Fi, IPTV and co-ax symbols grouped into TV points: symbols closer than SET_LINK are one point."""
    groups = []
    for x in syms:
        if x.item not in ("In-Room WiFi", "IPTV", "CO-AX"):
            continue
        near = [g for g in groups if any(math.hypot(x.x - m.x, x.y - m.y) <= SET_LINK for m in g)]
        groups = [g for g in groups if g not in near] + [[x] + [m for g in near for m in g]]
    return groups


def assign(syms, labels, guest, walls=None, glabels=None, far=None, fixed=None, sets=False):
    """-> rooms {name: Counter(item)}, guest room names, links [(x, y, tx, ty, item)], anchors {name: (x, y)}, place {skey: room}
    glabels: [(room number, x, y)] for the "GUEST ROOM-8" labels the drawing carries; far: a distance (pt) beyond which an
    outlet is not in any named room; fixed: {skey: room} the user said, which is final"""
    rooms, links, anchors, gnames, place, conf = collections.defaultdict(collections.Counter), [], {}, [], {}, {}
    fixed = fixed or {}
    for s in syms:  # a room the user chose is not guessed again
        if skey(s) in fixed:
            n = fixed[skey(s)]
            rooms[n][s.item] += 1
            anchors.setdefault(n, (s.x, s.y))
            links.append((s.x, s.y, anchors[n][0], anchors[n][1], s.item))
            place[skey(s)] = n
            conf[skey(s)] = ("hand", None)
    syms = [s for s in syms if skey(s) not in fixed]
    rest = syms
    if guest:
        # guest-room outlets are one CAD block at one scale: the dominant size of each tag is the guest-room one
        dom = {t: collections.Counter(s.size for s in syms if s.tag == t).most_common(1)[0][0]
               for t in ("TEL", "IPTV", "WAP") if any(s.tag == t for s in syms)}
        pick = lambda t: [s for s in syms if s.tag == t and s.size == dom.get(t)]
        tel, tv, wap = pick("TEL"), pick("IPTV"), pick("WAP")
        # More phones than labelled guest rooms means some phones are in corridors, lobbies or the gym. The labels then
        # say which phones are bedside phones; the rest are treated like any other outlet.
        by_label = bool(glabels) and 2 <= len(glabels) < len(tel) and len({g[0] for g in glabels}) == len(glabels)
        lim = None
        if by_label:
            D = np.array([[math.hypot(g[1] - p.x, g[2] - p.y) for p in tel] for g in glabels])
            ri, ci = linear_sum_assignment(D)
            lim = max(60.0, 3 * float(np.median([D[i, j] for i, j in zip(ri, ci)])))
            pairs = sorted((glabels[i][0], tel[j]) for i, j in zip(ri, ci) if D[i, j] <= lim)
            by_label = len(pairs) >= 2
            if by_label:
                tel = [p for _, p in pairs]
            if by_label and tv:  # only TVs near a bedside phone belong to a room; the gym's TV does not
                near = [min(math.hypot(a.x - p.x, a.y - p.y) for p in tel) for a in tv]
                lim = max(60.0, 3 * float(np.median(near)))
                tv = [a for a, d in zip(tv, near) if d <= lim]
        if by_label or (tel and len(tv) <= 2 * len(tel)):
            if by_label:
                name = {i: f"GUEST ROOM NO. {n:02d}" for i, (n, _) in enumerate(pairs)}
                order = list(range(len(tel)))
            else:
                # number clockwise round the floor from the top-left room (IMPCE's order on the Ghaziabad sheets)
                cx, cy = sum(s.x for s in tel) / len(tel), sum(s.y for s in tel) / len(tel)
                start = math.atan2(min(s.y for s in tel) - cy, min(s.x for s in tel) - cx)
                order = sorted(range(len(tel)), key=lambda i: (math.atan2(tel[i].y - cy, tel[i].x - cx) - start) % (2 * math.pi))
                name = {i: f"GUEST ROOM NO. {n:02d}" for n, i in enumerate(order, 1)}
            gnames = [name[i] for i in order]
            for i, s in enumerate(tel):
                rooms[name[i]][s.item] += 1
                place[skey(s)] = name[i]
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
                    place[skey(tv[a])] = name[j]
                    links.append((tv[a].x, tv[a].y, tel[j].x, tel[j].y, tv[a].item))
                wap_in = []
                for w in wap:
                    a = min(room_of_tv, key=lambda a: math.hypot(w.x - tv[a].x, w.y - tv[a].y))
                    if by_label and math.hypot(w.x - tv[a].x, w.y - tv[a].y) > lim:
                        continue  # not at a bedroom TV: handled like any other outlet
                    wap_in.append(w)
                    rooms[name[room_of_tv[a]]][w.item] += 1
                    place[skey(w)] = name[room_of_tv[a]]
                    links.append((w.x, w.y, tel[room_of_tv[a]].x, tel[room_of_tv[a]].y, w.item))
                # co-ax (found by shape) feeds a TV: one per TV, matched globally for the same back-to-back reason
                # ponytail: a guest-floor co-ax away from any TV (corridor) still goes to the nearest TV's room
                cx, tvs = [s for s in syms if s.item == "CO-AX"], list(room_of_tv)
                if by_label:
                    cx = [c for c in cx if min(math.hypot(c.x - tv[a].x, c.y - tv[a].y) for a in tvs) <= lim]
                if cx:
                    D = np.array([[math.hypot(c.x - tv[a].x, c.y - tv[a].y) for a in tvs] for c in cx])
                    for i, j in zip(*linear_sum_assignment(np.hstack([D] * -(-len(cx) // len(tvs))))):
                        r = room_of_tv[tvs[j % len(tvs)]]
                        rooms[name[r]][cx[i].item] += 1
                        place[skey(cx[i])] = name[r]
                        links.append((cx[i].x, cx[i].y, tel[r].x, tel[r].y, cx[i].item))
                used = tel + [tv[a] for a in room_of_tv] + wap_in + cx
            ids = set(map(id, used))
            rest = [s for s in syms if id(s) not in ids]
    setroom = {}  # a TV point's three symbols go to one room, chosen from the point's middle
    if sets:
        for g in tv_sets(rest):
            mid = Sym("", "IPTV", sum(m.x for m in g) / len(g), sum(m.y for m in g) / len(g), 0)
            sp = [l for l in labels if not SHAFT.search(l[0]) and not WET.search(l[0]) and not NOTLABEL.search(l[0])] if labels else labels
            if sp:
                for m in g:
                    setroom[skey(m)] = pick_room(mid, sp, walls)
    if sets:  # notes such as "LINTEL AS INTERIOR" and furniture such as CONSOLE are not rooms
        labels = [l for l in labels if not NOTLABEL.search(l[0])]
    for s in rest:
        pool = [l for l in labels if not SHAFT.search(l[0]) and not (WET.search(l[0]) and s.item not in ("Telephone", "Data"))] if labels else labels
        if s.item == "Outdoor WiFi" and labels:  # an outdoor point is in an outdoor area, never in the nearest indoor room
            pool = [l for l in pool if OUTDOORS.search(l[0])]
        how, alt = "none", None
        if skey(s) in setroom:
            n, r, how, alt = setroom[skey(s)]
            tx, ty = (r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2
        elif pool:
            n, r, how, alt = pick_room(s, pool, walls)
            tx, ty = (r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2
            if far and math.hypot(s.x - tx, s.y - ty) > far:  # corridors and open areas have no room name: don't borrow a far one
                n, tx, ty, how, alt = "COMMON AREA", s.x, s.y, "none", None
        elif labels:  # every nearby room name is one this item can't be in
            n, tx, ty = "COMMON AREA", s.x, s.y
        else:
            n, tx, ty = "GENERAL", s.x, s.y
        rooms[n][s.item] += 1
        place[skey(s)] = n
        conf[skey(s)] = (how, alt)
        anchors.setdefault(n, (tx, ty))
        links.append((s.x, s.y, tx, ty, s.item))
    if sets:  # the bedrooms are this drawing's "guest rooms": they are listed last and their phones are the bedside phones
        gnames = sorted((n for n in rooms if BEDROOM.search(n)), key=lambda n: [int(x) for x in re.findall(r"\d+", n)] or [0])
    return rooms, gnames, links, anchors, place, conf


def floor_from_sheet(spans, known):
    """The title block and the file name don't name the floor: look for a floor heading anywhere on the sheet (the
    biggest text wins), then for the matrix floor whose room names turn up on it."""
    for t, _, _, _ in sorted(spans, key=lambda s: -s[2]):
        # a heading ("FIRST FLOOR ICT LAYOUT"), not a note on the plan ("OPEN TERRACE FOR MEP SERVICES")
        if re.search(r"FLOOR|FLR|BASEMENT|TERRACE|GROUND", t, re.I) and re.search(r"PLAN|LAYOUT|ICT", t, re.I) and floor_keys(t):
            return floor_keys(t)
    if known:
        seen = {norm(t) for t, _, _, _ in spans}
        hits = sorted(((sum(norm(n) in seen for n in names), k) for k, names in known.items()), reverse=True)
        if hits and hits[0][0] >= 3 and (len(hits) == 1 or hits[0][0] >= 2 * hits[1][0]):
            return [hits[0][1]]
    return []


def resolve_floors(drawings, known, reread):
    """Give each drawing that doesn't say its floor one of the floors still without a drawing (the matrix's floors, or
    the next free numbers when there's no matrix), in file order. reread(drawing, key) reads it again as that floor.
    -> (drawings, errors)"""
    taken = {k for d in drawings for k in d["keys"]}
    free = [k for k in sorted(known) if k not in taken] if known else [k for k in range(0, 100) if k not in taken]
    out, errors = [], []
    for d in drawings:
        if d["keys"]:
            out.append(d)
        elif free:
            k = free.pop(0)
            d = reread(d, k)
            d["flags"] = [f"The drawing doesn't say which floor it is, so it was taken to be {floor_name(k)} (the next floor "
                          f"without a drawing). If that's wrong, put the floor in the file name, for example 'FF' or '2nd Floor'."] + d["flags"]
            out.append(d)
        else:
            errors.append(f"{os.path.basename(d['path'])}: couldn't tell which floor this is, and every floor already has a drawing")
    return out, errors



def sheet_frame(paths, M, page_rect):
    """The drawing border: the biggest rectangle that fits inside the sheet. Anything outside it is not on the plan."""
    best = None
    for p in paths:
        r = fitz.Rect(p["rect"]) * M
        if 0.6 * page_rect.width < r.width < page_rect.width - 4 and 0.6 * page_rect.height < r.height < page_rect.height - 4:
            if best is None or abs(r) > abs(best):
                best = r
    return best


def colour_hist(pieces):
    h = collections.Counter()
    for p in pieces:
        c = p.get("fill") or p.get("color")
        h[tuple(round(v, 1) for v in c) if c else None] += 1
    return h


def hist_sim(a, b):
    keys = set(a) | set(b)
    dot = sum(a[k] * b[k] for k in keys)
    return dot / (math.sqrt(sum(v * v for v in a.values())) * math.sqrt(sum(v * v for v in b.values())) or 1)


def ict_blobs(paths, M, layers, skip):
    """Groups of touching pieces on the layers the legend symbols are drawn on: [(Rect, [pieces])]. One blob is one symbol,
    or a few symbols drawn side by side (a TV's IPTV, Wi-Fi and co-ax)."""
    pieces = []
    for p in paths:
        if (p.get("layer") or "").rsplit("$", 1)[-1] in layers:
            r = fitz.Rect(p["rect"]) * M
            if not skip(fitz.Point((r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2)):
                pieces.append((r, p))
    if not pieces:
        return []
    parent = list(range(len(pieces)))

    def find(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i
    cent = np.array([[(r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2] for r, _ in pieces])
    tree = cKDTree(cent)
    for i, (r, _) in enumerate(pieces):
        grown = fitz.Rect(r.x0 - 1, r.y0 - 1, r.x1 + 1, r.y1 + 1)
        for j in tree.query_ball_point(cent[i], r=max(r.width, r.height) + 40):
            if j > i and grown.intersects(pieces[j][0]):
                parent[find(j)] = find(i)
    groups = collections.defaultdict(list)
    for i in range(len(pieces)):
        groups[find(i)].append(i)
    out = []
    for idx in groups.values():
        R = fitz.Rect(pieces[idx[0]][0])
        for i in idx[1:]:
            R |= pieces[i][0]
        out.append((R, [pieces[i][1] for i in idx]))
    return out


def blob_syms(row, paths, M, skip, prects):
    """Copies of a legend symbol that stands on its own (the bathroom telephone's icon): groups of touching pieces, in the
    icon's own colours and layers, made of about as many pieces as the legend's drawing. Used for symbols with no text tag
    whose shape the matcher can't follow. Taking only the icon's colours keeps it apart from a symbol drawn beside it."""
    tmpl = [p for p, (pr, _) in zip(paths, prects) if holds(row["cell"], pr)]
    if len(tmpl) < 15:
        return []
    cols = set(colour_hist(tmpl))
    lay = {(p.get("layer") or "").rsplit("$", 1)[-1] for p in tmpl} - {""}
    own = lambda p: (lambda c: tuple(round(v, 1) for v in c) if c else None)(p.get("fill") or p.get("color")) in cols
    blobs = ict_blobs([p for p in paths if own(p)], M, lay, skip)
    return [Sym("", row["item"], (R.x0 + R.x1) / 2, (R.y0 + R.y1) / 2, 0) for R, ps in blobs
            if 0.75 * len(tmpl) <= len(ps) <= 1.3 * len(tmpl)]


def merge_found(tagged, shaped, tol=30.0):
    """Symbols seen by text tag and by shape: each symbol once. A shape match with no tag beside it is a symbol the tags missed.
    -> (symbols, tag count, shape count) per item"""
    out, counts = list(tagged), {}
    for item in {s.item for s in tagged} | {s.item for s in shaped}:
        T = [s for s in tagged if s.item == item]
        S_ = [s for s in shaped if s.item == item]
        counts[item] = (len(T), len(S_))
        if T and S_:
            D = np.array([[math.hypot(t.x - s.x, t.y - s.y) for s in S_] for t in T])
            ri, ci = linear_sum_assignment(np.where(D <= tol, D, 1e6))
            matched = {j for i, j in zip(ri, ci) if D[i, j] <= tol}
            out += [s for j, s in enumerate(S_) if j not in matched]
        else:
            out += S_
    return out, counts


def read_drawing(path, known=None, force=None):
    """known: {floor key: room names in the current matrix}, so rooms written small on the drawing still count.
    force: the floor to use when the sheet doesn't say."""
    page = fitz.open(path)[0]
    M = page.rotation_matrix  # work in the orientation the sheet is viewed in
    words = [(fitz.Rect(w[:4]) * M, w[4]) for w in page.get_text("words")]
    if len(words) < 20:  # a real IT layout carries hundreds of words; without text there is nothing to count
        img = sum(abs(fitz.Rect(i["bbox"]) & page.rect) for i in page.get_image_info())
        if img > 0.5 * abs(page.rect):
            raise ValueError("it's a scanned image, so there's no text to read. Export the PDF from AutoCAD instead of scanning it.")
        raise ValueError("it has no readable text (the text was probably turned into lines when it was saved). "
                         "Export it again from AutoCAD as a normal PDF.")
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
    title, project, dwg, rev = (safe_cell(v) if v else v for v in (title, project, dwg, rev))
    keys = force or floor_keys(title or "") or floor_keys(os.path.basename(path)) or floor_from_sheet(spans, known)
    legend, box = read_legend(words, spans)
    sig_item = {r["sig"]: r["item"] for r in legend if r["sig"] and r["item"]}
    # Rooms are named in any colour and any size (GUEST LIFT LOBBY in black, the pantry's small purple lines): take every line
    # that names a kind of space, and the lines stacked right beside it, so "OPEN" + "OFFICES" become one name.
    have = {(t.strip(), round(r.x0), round(r.y0)) for t, r, _ in lines}
    okspan = lambda r: not has(box, (r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2) and r.x0 < (tb_x or 1e9)
    nodim = lambda t: re.sub(r"\s+", " ", DIMS.sub(" ", t.upper())).strip()  # "BED ROOM-1 6530 X 3930" names a room; its size is not part of the name
    seeds = [(t.strip(), r, sz) for t, r, sz, c in spans
             if not gray(c) and sz >= 3.0 and ROOMISH.search(nodim(t)) and not NOTLABEL.search(nodim(t)) and not BLACKSKIP.search(nodim(t))
             and not FURNITURE.search(nodim(t)) and okspan(r)]
    for t, r, sz in seeds:
        if (t, round(r.x0), round(r.y0)) not in have:
            lines.append((t, r, sz)); have.add((t, round(r.x0), round(r.y0)))
    for t, r, sz, c in spans:  # neighbours of a room name: the other lines of the same label
        u = t.strip().upper()
        if (t.strip(), round(r.x0), round(r.y0)) in have or sz < 3.0 or not re.search(r"[A-Z]{3}", u) or NOTLABEL.search(u) or not okspan(r):
            continue
        if any(abs(sz - z) < 2.0 and -0.3 * z <= (r.y0 - q.y1) < 1.3 * z and abs((r.x0 + r.x1) - (q.x0 + q.x1)) / 2 < max(q.width, r.width) / 2 + z
               or abs(sz - z) < 2.0 and -0.3 * z <= (q.y0 - r.y1) < 1.3 * z and abs((r.x0 + r.x1) - (q.x0 + q.x1)) / 2 < max(q.width, r.width) / 2 + z
               for _, q, z in seeds):
            lines.append((t.strip(), r, sz)); have.add((t.strip(), round(r.x0), round(r.y0)))
    by_text = collections.defaultdict(set)
    for (t, _), it in sig_item.items():
        by_text[t].add(it)
    paths = page.get_cdrawings()
    # grid lines are labelled with letters in circles (a circled "D" is not a Data point): four curves round a big letter
    bubbles = []
    for p in paths:
        pr = fitz.Rect(p["rect"]) * M
        if len(p["items"]) == 4 and all(i[0] == "c" for i in p["items"]) and 8 <= pr.width <= 40 and abs(pr.width - pr.height) < 2:
            bubbles.append(pr)
    in_bubble = lambda r: any(b.contains(fitz.Point((r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2)) and (r.y1 - r.y0) >= 0.4 * b.height for b in bubbles)
    syms = []
    for t, r, sz, c in spans:
        if t in TAGS and not gray(c) and not box.intersects(r) and r.x0 < (tb_x or 1e9) and not (len(t) == 1 and in_bubble(r)):  # only single letters: a TEL tag in a round phone symbol is a real outlet
            it = sig_item.get((t, c)) or (next(iter(by_text[t])) if len(by_text[t]) == 1 else TAGS[t])
            syms.append(Sym(t, it, (r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2, round(sz, 1)))
    frame = sheet_frame(paths, M, page.rect)
    if frame is not None:
        frame = fitz.Rect(frame.x0 + 10, frame.y0 + 10, frame.x1 - 10, frame.y1 - 10)  # a symbol on the border line is cut by it
    inside = lambda x, y: frame is None or has(frame, x, y)
    syms = [s for s in syms if inside(s.x, s.y)]  # a symbol hanging off the sheet's border is not on the plan
    skip = lambda p: has(box, p.x, p.y) or p.x >= (tb_x or 1e9) or not inside(p.x, p.y)
    # Counted from the drawing only; the legend's quantities are never used. Every legend symbol is looked for twice, by its
    # text tag and by its drawn shape. A symbol both see counts once; one that only the shape sees is added.
    syms, seen = merge_found(syms, shape_syms(paths, M, [r for r in legend if r["item"]], skip))
    # the layers the legend symbols are drawn on hold every ICT mark on the plan
    prects = [(fitz.Rect(p["rect"]) * M, (p.get("layer") or "").rsplit("$", 1)[-1]) for p in paths]  # once: 60,000 paths
    ict = {lay for r in legend for pr, lay in prects if holds(r["cell"], pr)}
    blobs = ict_blobs(paths, M, ict - {""}, skip)
    bath_syms = [b for r in legend if r.get("bath") for b in blob_syms(r, paths, M, skip, prects)]
    leg = collections.Counter()
    for r in legend:  # shown beside the counts for reference only
        if r["item"] and r["qty"] is not None:
            leg[r["item"]] += r["qty"]
    walls = Walls(paths, M)
    # "GUEST ROOM-8" labels, whatever their colour: the drawing's own list of guest rooms
    glabels = [(int(m.group(1)), (r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2) for t, r, _, _ in spans
               if (m := re.match(r"GUEST\s*ROOM\s*[-–]?\s*(?:NO\.?)?\s*(\d+)\s*$", t.strip(), re.I))]
    ctx = dict(labels=room_labels(lines, [n for k in keys for n in (known or {}).get(k, [])]), walls=walls if len(walls) else None,
               glabels=glabels, far=FAR_FRAC * max(page.rect.width, page.rect.height))
    # every ICT mark on the plan should belong to a counted symbol; one that doesn't is reported, not guessed at
    marks = [(s.x, s.y) for s in syms] + [(b.x, b.y) for b in bath_syms]
    lost = [R for R, ps in blobs if len(ps) >= 4  # the smallest legend symbol is 5 pieces; single lines are cables and linework
            and not any(fitz.Rect(R.x0 - 22, R.y0 - 22, R.x1 + 22, R.y1 + 22).contains(fitz.Point(x, y)) for x, y in marks)]
    d = dict(path=path, keys=keys, title=title, project=project, dwg=dwg, rev=rev, legend=leg, ctx=ctx, syms=syms, bsyms=bath_syms,
             lost=[((R.x0 + R.x1) / 2, (R.y0 + R.y1) / 2) for R in lost], size=(page.rect.width, page.rect.height),
             unused=[f"The legend lists '{r['desc']}', but the matrix has no column for it, so it wasn't counted."
                     for r in legend if not r["item"] and not r.get("bath")])
    d.update(summarize(d, seen))
    return d


def summarize(d, seen=None):
    """Counts, rooms and notes from a drawing's symbols (d['syms'], d['bsyms']) and its unresolved marks (d['lost']).
    Called again after the user adds or removes symbols on the check screen."""
    syms, bath_syms, ctx, seen = d["syms"], d["bsyms"], d["ctx"], seen or {}
    plan = collections.Counter(s.item for s in syms)
    items = {it: plan[it] for it in ITEMS if plan[it]}
    guest = "In-Room WiFi" in items
    villa = guest and villa_like(syms, ctx["labels"], ctx["glabels"])
    rooms, gnames, links, anchors, place, conf = assign(syms, ctx["labels"], guest and not villa, ctx["walls"], ctx["glabels"], far=ctx["far"],
                                                        fixed=d.get("fixed"), sets=villa)
    flags = []
    for it in items:
        tc, sc = seen.get(it, (0, 0))
        if tc and sc and tc != sc:  # the two ways of counting disagree: say so, whichever is right
            flags.append(f"{it}: {tc} found by text tag and {sc} by shape. Counted {items[it]} (what either method saw, each once). Check it on the review PDF.")
        placed = sum(c[it] for c in rooms.values())
        if placed != items[it]:
            flags.append(f"{it}: only {placed} of {items[it]} could be matched to a room. Check the room sheet.")
    bedside = sum(rooms[n]["Telephone"] for n in gnames) if gnames else None
    bath = len(bath_syms)  # bathroom phones, counted from the drawing
    if bath:
        flags.append(f"Bathroom telephones: {bath} found on the drawing. They go into Consolidated 'Telephone for Bathroom'; "
                     "the floor sheet has no column for them.")
    if rooms.get("COMMON AREA"):
        flags.append(f"{sum(rooms['COMMON AREA'].values())} outlets are far from every room name (corridors, lobbies, open areas) "
                     "and are listed under COMMON AREA. Check the review PDF.")
    if d["lost"]:
        where = ", ".join(f"({x:.0f}, {y:.0f})" for x, y in d["lost"][:6])
        flags.append(f"{len(d['lost'])} ICT marks on the plan are not part of any symbol IMPort recognised, so they are not counted "
                     f"(near {where}{', ...' if len(d['lost']) > 6 else ''}). Look at them on the drawing.")
    return dict(bath=bath, marks=[(s.x, s.y) for s in syms] + [(b.x, b.y) for b in bath_syms], plan=plan, items=items, rooms=rooms,
                gnames=gnames, bedside=bedside, links=links, anchors=anchors, place=place, conf=conf, flags=flags)


def recount(d, remove=(), add=(), resolved=(), move=None):
    """Apply the user's corrections from the check screen: remove = ids of symbols counted by mistake (indexes into
    d['syms'], bathroom phones numbered after them), add = (item, x, y) of symbols IMPort missed, resolved = every unexplained mark
    the user has looked at. Returns the drawing with its counts rebuilt, and a record of what was changed by hand."""
    remove, n = set(remove), len(d["syms"])
    kept = [s for i, s in enumerate(d["syms"]) if i not in remove]
    bkept = [s for i, s in enumerate(d["bsyms"]) if n + i not in remove]
    add = [(a + (None,))[:4] for a in add]  # (item, x, y, room the user picked or None)
    extra = [Sym("", it, float(x), float(y), 0) for it, x, y, _ in add if it in ITEMS]
    bextra = [Sym("", None, float(x), float(y), 0) for it, x, y, _ in add if it == BATH]
    changes = [("Removed", s.item or BATH, s.x, s.y) for i, s in enumerate(d["syms"]) if i in remove] + \
              [("Removed", BATH, s.x, s.y) for i, s in enumerate(d["bsyms"]) if n + i in remove] + \
              [("Added", it, float(x), float(y)) for it, x, y, _ in add if it in ITEMS or it == BATH]
    fixed = {skey(d["syms"][int(i)]): safe_cell(str(r).strip().upper()) for i, r in (move or {}).items()
             if int(i) < n and int(i) not in remove and str(r).strip()}
    fixed.update({skey(s): safe_cell(str(r).strip().upper()) for s, (it, x, y, r) in zip(extra, [a for a in add if a[0] in ITEMS]) if r})
    for i, r in fixed.items():
        changes.append(("Room set to " + r, i[2], i[0], i[1]))
    e = dict(d, syms=kept + extra, bsyms=bkept + bextra, lost=[], ignored=[(float(x), float(y)) for x, y in resolved], fixed=fixed)
    e.update(summarize(e))
    e["changes"] = changes
    return e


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
        rows, rownums, nc, total = [], [], name_col(ws, hr), None
        for r in range(hr + 1, ws.max_row + 1):
            name = ws.cell(r, nc).value
            if str(name).strip().upper() == "TOTAL" or any(str(ws.cell(r, c).value).startswith("=") for c in cols):
                total = r
                break
            if name and str(name).strip():
                rows.append((safe_cell(str(name).strip()), {cols[c]: ws.cell(r, c).value for c in cols if num(ws.cell(r, c).value)}))
                rownums.append(r)
        prev["floors"][keys[0]] = dict(sheet=ws.title, a2=ws["A2"].value, rows=rows, rownums=rownums, hr=hr, nc=nc,
                                       colidx={v: c for c, v in cols.items()}, total=total)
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

    def plate(cols, guess):
        """set the wall plates; True when they had to be guessed"""
        if ports(cols) in plates:
            cols["N"], cols["O"] = plates[ports(cols)]
            return False
        cols["N"], cols["O"] = estimate_plates(cols)
        return guess

    match = collections.defaultdict(list)
    for n in dc:
        s, k = max(((score(n, pn), k) for k, (pn, _) in enumerate(prev_rows)), default=(0, None))
        if s >= 0.88:
            match[k].append(n)
    rows = []
    for k, (pn, pc) in enumerate(prev_rows):
        cols = {c: v for c, v in pc.items() if c not in DCOLS}
        note = []
        if k in match:
            for n in match[k]:
                for c, v in dc[n].items():
                    cols[c] = cols.get(c, 0) + v
            if match[k] != [pn]:
                note.append(("renamed", "Called " + " + ".join(f"'{n}'" for n in match[k]) + " on the drawing.",
                             f"{pn} = " + " + ".join(match[k])))
            if ports(cols) != ports(pc) and plate(cols, True):
                note.append(("plates", "Outlets changed, so the wall plates are a guess. Please check.", pn))
        elif any(pc.get(c) for c in DCOLS):
            note.append(("cleared", "No outlets found for this room on the drawing, so its counts were cleared. Check the review PDF.", pn))
        rows.append([pn, cols, note])
    taken = {n for v in match.values() for n in v}
    new = [n for n in sorted(dc, key=lambda n: (n in fl["gnames"], n)) if n not in taken]
    for n in new:
        cols = dict(dc[n])
        note = [("new", "New room (not in the current matrix).", n)] if prev_rows else []
        if plate(cols, True):
            note.append(("plates", "Wall plates are a guess. Please check.", n))
        rows.append([n, cols, note])
    return rows


def room_review(floor, rows, review):
    """One check-list line per floor for each kind of room note; each room keeps its own note on the Floors tab."""
    by = collections.defaultdict(list)
    for _, _, note in rows:
        for kind, _, label in note:
            by[kind].append(label)
    rooms = lambda v: f"{len(v)} room{'s' if len(v) > 1 else ''}"
    if by["cleared"]:
        # a cleared room next to a new one with a close name is usually the same room renamed on the drawing
        alike = [f"{a} -> {b}" for a in by["cleared"] for r, b in [max(((difflib.SequenceMatcher(None, norm(a), norm(b)).ratio(), b)
                 for b in by["new"]), default=(0, ""))] if r >= 0.75]
        review.append([floor, "Room", rooms(by["cleared"]), "", "", "", "",
                       "Had outlets in the current matrix, but none were found on the drawing, so their counts were cleared: "
                       + ", ".join(by["cleared"]) + "." + (f" Maybe renamed: {', '.join(alike)}." if alike else "")
                       + " Check the review PDF."])
    for kind, typ, text in (("new", "New", "Added as new rows"),
                            ("plates", "Plates", "Outlets changed, so the wall plates were guessed"),
                            ("renamed", "Names", "Matched to a slightly different name on the drawing")):
        if by[kind]:
            review.append([floor, typ, rooms(by[kind]), "", "", "", "", f"{text}: " + ", ".join(by[kind]) + "."])


def style_row(ws, r, styles, height):
    for i, s in enumerate(styles, 1):
        ws.cell(r, i)._style = copy(s)
    ws.row_dimensions[r].height = height


REVIEW_HEAD = ["Floor", "Type", "Room / item", "Legend", "Plan", "Previous", "New", "Note"]


def prepare(drawings, prev, review):
    """-> floors {key: drawing}, plates {outlet mix: (single, dual)}, sorted floor keys."""
    floors = {}
    for d in drawings:
        for k in d["keys"]:
            if k in floors:  # the later file silently replaced the earlier one before this note
                review.append([floor_name(k), "Drawing", "", "", "", "", "", f"Two drawings are for {floor_name(k)}: "
                               f"{os.path.basename(floors[k]['path'])} and {os.path.basename(d['path'])}. Only the second was counted. "
                               "If one is a different level (a lower or mezzanine floor), say so in its title."])
            floors[k] = d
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
                           "The number of guest rooms changed, so rooms were renumbered from 01, going clockwise."])
        elif pg and d["gnames"]:
            ren = dict(zip(d["gnames"], sorted(pg, key=lambda n: [int(x) for x in re.findall(r"\d+", n)])))
            d["rooms"] = {ren.get(n, n): c for n, c in d["rooms"].items()}
            d["anchors"] = {ren.get(n, n): p for n, p in d["anchors"].items()}
            d["gnames"] = [ren[n] for n in d["gnames"]]
    return floors, plates, keys


def count_rows(review, k, fl, pc):
    """Per-item legend / drawing / old / new rows for one floor."""
    pv = pc.get("vals", {})
    for it, (_, _, col) in ITEMS.items():
        old = num(pv.get("M")) + num(pv.get("N")) + num(pv.get("O")) if it == "Telephone" else pv.get(col)
        new = fl["items"].get(it, 0)
        if new or old:
            review.append([floor_name(k), "Count", it, fl["legend"].get(it, ""), fl["plan"].get(it, ""), "" if old is None else old,
                           new, "" if not pc or old == new else "Different from the current matrix."])


def cons_inputs(fl, old_o, sums_k):
    """Consolidated input cells for one drawn floor: counts from the drawing, manual totals from its sheet."""
    v = {col: fl["items"].get(it, 0) for it, (_, _, col) in ITEMS.items()}
    bath = fl.get("bath") or 0  # bathroom phones the legend lists on their own row
    v["O"] = bath or num(old_o)
    v["N"] = fl["bedside"] or 0
    # a legend that lists bathroom phones separately doesn't count them in TELEPHONE; otherwise they are inside it
    v["M"] = max(0, fl["items"].get("Telephone", 0) - v["N"] - (0 if bath else v["O"]))
    v.update({cc: sums_k[fc] for fc, cc in MANUAL.items()})
    return v


def rack_units(sz, X, Y, Z):
    return sum(num(sz.get(c)) for c in ("AS", "AT", "AU", "AV", "AJ", "AK")) + 2 * (math.ceil(Z / 24 * 2) + math.ceil((X + Y) / 24))


def check_sizing(review, where, X, Y, Z, sz):
    """Flag kept equipment that no longer fits the ports; IMPCE's choice itself is never changed."""
    cap = lambda a24, a48: 24 * num(sz.get(a24)) + 48 * num(sz.get(a48))
    for what, ports, a24, a48 in (("PoE", X, "AS", "AT"), ("non-PoE", Y, "AU", "AV")):
        if ports > cap(a24, a48):
            m24, m48 = switch_mix(ports)
            review.append([where, "Sizing", f"{what} switches", "", "", cap(a24, a48), ports,
                           f"{ports} {what} points, but the switches only have {cap(a24, a48)} ports. Suggest {' + '.join(f'{n} x {p}-port' for n, p in ((m24, 24), (m48, 48)) if n)}."])
    units, rack = rack_units(sz, X, Y, Z), sum(u * num(sz.get(c)) for c, u in RACKS + [("AQ", 42)])
    if units + RACK_SPARE_U > rack:
        review.append([where, "Sizing", "rack", "", "", f"{rack}U", f"{units}U",
                       f"The equipment needs {units}U plus {RACK_SPARE_U}U spare, but the rack is {rack}U. Suggest a {dict(RACKS)[pick_rack(units)]}U rack."])


def build(drawings, prev, out):
    """New project (no current matrix): lay the workbook out from template.xlsx."""
    wb = openpyxl.load_workbook(TEMPLATE)
    skel, cons = wb["FLOOR"], wb["Consolidated Details"]
    review = [REVIEW_HEAD]
    prev = prev or dict(title=None, floors={}, cons={}, groups=[], spare={})
    title = prev["title"] or next((d["project"] for d in drawings if d["project"]), "")
    floors, plates, keys = prepare(drawings, prev, review)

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
            rows = [[n, dict(c), []] for n, c in (pf["rows"] if pf else [])]
            review.append([floor_name(k), "Carried", "", "", "", "", "", "No drawing for this floor. Copied as it was from the current matrix."])
        for i, (n, cols, note) in enumerate(rows):
            r = 6 + i
            style_row(sh, r, fst[6], fh[6])
            sh.cell(r, 1, i + 1)
            sh.cell(r, 2, n)
            for c, v in cols.items():
                if num(v):
                    sh[f"{c}{r}"] = v
        t = 6 + len(rows)
        style_row(sh, t, fst[7], fh[7])
        sh.cell(t, 2, "TOTAL")
        for c in "CDEFGHIJKLMNO":
            sh[f"{c}{t}"] = f"=SUM({c}6:{c}{t - 1})" if rows else 0
        sums[k] = {c: sum(num(cols.get(c)) for _, cols, _ in rows) for c in "CDEFGHIJKLMNO"}
        room_review(floor_name(k), rows, review)
        rooms_out[floor_name(k)] = [dict(name=n, cols={c: v for c, v in cols.items() if num(v)}, note=" ".join(t for _, t, _ in note))
                                    for n, cols, note in rows]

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
            v.update(cons_inputs(fl, v.get("O"), sums[k]))
        cons.cell(r, 1, r - 3)
        cons.cell(r, 2, pc.get("name") or (fl and len(fl["keys"]) == 1 and fl["title"]) or floor_name(k))
        for c, x in v.items():
            cons[f"{c}{r}"] = x
        for c in "HIJKMNOPQRSTUV":
            if cons[f"{c}{r}"].value is None:
                cons[f"{c}{r}"] = 0
        if fl:
            count_rows(review, k, fl, pc)
    for d in drawings:
        for f in d["flags"]:
            review.append([" & ".join(floor_name(k) for k in d["keys"]), "Drawing", "", "", "", "", "", f])
        for f in d["unused"]:
            review.append([" & ".join(floor_name(k) for k in d["keys"]), "Unused", "", "", "", "", "", f])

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
            review.append([floor_name(g[0]), "Sizing", "IDF", "", "", "", "", "No rack is assigned to this floor, so its points aren't counted in any rack or switch."])
            continue
        idfs += 1
        s = lambda cols: sum(num(cons[f"{c}{pos[k]}"].value) for k in g for c in cols)
        X, Y, Z = s("PQRS"), s("HIJK"), s("MNO")
        old = next((sz for ks, sz in prev["groups"] if ks == frozenset(g)), None)
        if old:  # keep IMPCE's equipment choice, only check it still fits
            sz = old
            check_sizing(review, floor_name(g[0]), X, Y, Z, sz)
        else:
            sz = {"AI": 2, "AJ": 1, "AW": 2}
            (sz["AS"], sz["AT"]), (sz["AU"], sz["AV"]) = switch_mix(X), switch_mix(Y)
            sz[pick_rack(rack_units(sz, X, Y, Z))] = 1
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
        review.append(["SERVER ROOM", "Sizing", "racks", "", "", "", "", "Server room racks weren't worked out. Fill them in by hand (columns AP/AQ)."])
    elif num(ps["vals"].get("AK")) < need:
        review.append(["SERVER ROOM", "Sizing", "48-port LIU", "", "", ps["vals"].get("AK"), need, f"{idfs} floor racks need {need} fibre panels (48-port LIU); the current matrix has {ps['vals'].get('AK')}."])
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

    wb.remove(skel)
    wb.save(out)
    restore_theme(TEMPLATE, out)
    return review, [floor_name(k) for k in keys], rooms_out


# references in a formula, single cells or ranges (sheet-qualified refs aren't used in the matrix)
REF = re.compile(r"(?<![A-Za-z!$])(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?(?![\d(])")


def insert_row(ws, at):
    """Insert a blank row at `at` styled like the row above, keeping formulas and merges right (openpyxl
    itself only moves cell values). References at or below `at` move down, and a multi-row range that ends
    just above `at` grows to take the new row, so a TOTAL =SUM(C6:C37) also counts a room added at row 38."""
    grow = lambda r1, r2: r2 >= at or (r2 == at - 1 and r1 < r2)

    def fix(m):
        r1 = int(m.group(4))
        a = f"{m.group(1)}{m.group(2)}{m.group(3)}{r1 + (r1 >= at)}"
        if m.group(6) is None:
            return a
        r2 = int(m.group(8))
        return f"{a}:{m.group(5)}{m.group(6)}{m.group(7)}{r2 + grow(r1, r2)}"

    moved = [(m.min_col, m.min_row, m.max_col, m.max_row) for m in ws.merged_cells.ranges if grow(m.min_row, m.max_row)]
    kept = {(r, c): copy(ws.cell(r, c)._style) for c1, r1, c2, r2 in moved for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)}
    for c1, r1, c2, r2 in moved:
        ws.unmerge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    heights = {r: d.height for r, d in list(ws.row_dimensions.items()) if r >= at}
    ws.insert_rows(at)
    for r in sorted(heights, reverse=True):
        ws.row_dimensions[r + 1].height = heights[r]
    ws.row_dimensions[at].height = ws.row_dimensions[at - 1].height
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                c.value = REF.sub(fix, c.value)
    for (r, c), st in kept.items():  # unmerging drops the borders of the inner cells; put them back
        ws.cell(r + (r >= at), c)._style = st
    for c in ws[at - 1]:
        ws.cell(at, c.column)._style = copy(c._style)
    for c1, r1, c2, r2 in moved:
        ws.merge_cells(start_row=r1 + (r1 >= at), start_column=c1, end_row=r2 + grow(r1, r2), end_column=c2)


def update(drawings, prev_path, out):
    """Write the drawing counts into a copy of the user's own matrix: same sheets, rows, merges, formulas
    and styles. Only count cells change; rooms or floors that are new on the drawings get rows / sheets
    inserted in the same style."""
    prev = read_previous(prev_path)
    wb = openpyxl.load_workbook(prev_path)
    review = [REVIEW_HEAD]
    floors, plates, keys = prepare(drawings, prev, review)
    sums, rooms_out = {}, {}
    for k in keys:
        pf, fl = prev["floors"].get(k), floors.get(k)
        if not fl:
            review.append([floor_name(k), "Carried", "", "", "", "", "", "No drawing for this floor. Left as it was in the current matrix."])
            if pf:
                rooms_out[floor_name(k)] = [dict(name=n, cols={c: v for c, v in cols.items() if num(v)}, note="") for n, cols in pf["rows"]]
            continue
        if pf:
            ws, slots, old_rows = wb[pf["sheet"]], list(pf["rownums"]), pf["rows"]
        else:  # floor not in the current matrix: copy the nearest floor sheet's layout and empty it
            src = min((f for f in prev["floors"].items() if not any(m.min_row > f[1]["hr"] for m in wb[f[1]["sheet"]].merged_cells.ranges)),
                      key=lambda f: abs(f[0] - k), default=None)
            if not src:
                review.append([floor_name(k), "Room", "", "", "", "", "", "Couldn't add a sheet for this floor; its rooms are only in the review."])
                continue
            pf = dict(src[1])
            ws = wb.copy_worksheet(wb[pf["sheet"]])
            ws.title = floor_name(k)
            wb.move_sheet(ws, wb.sheetnames.index(pf["sheet"]) + (1 if src[0] < k else 0) - len(wb.sheetnames) + 1)
            ws["A2"] = floor_name(k)
            for r in pf["rownums"]:
                for c in ws[r]:
                    c.value = None
            slots, old_rows = list(pf["rownums"]), []
            review.append([floor_name(k), "Room", "", "", "", "", "", f"New floor: added a sheet laid out like '{src[1]['sheet']}'."])
        rows = merge_rows(fl, old_rows, plates)
        total, serial = pf["total"], max([num(ws.cell(r, 1).value) for r in slots] or [0])
        for i, (n, cols, note) in enumerate(rows):
            if i < len(slots):
                r = slots[i]
            else:
                r = total or ws.max_row + 1
                if total:
                    insert_row(ws, r)
                    total += 1
                serial += 1
                ws.cell(r, 1, serial)
            if i >= len(old_rows):
                ws.cell(r, pf["nc"], n)
                if i < len(slots):
                    ws.cell(r, 1, i + 1)
            for std, c in pf["colidx"].items():
                if std in DCOLS or std in "NO":
                    ws.cell(r, c).value = cols.get(std) or None
        sums[k] = {c: sum(num(cols.get(c)) for _, cols, _ in rows) for c in "CDEFGHIJKLMNO"}
        room_review(floor_name(k), rows, review)
        rooms_out[floor_name(k)] = [dict(name=n, cols={c: v for c, v in cols.items() if num(v)}, note=" ".join(t for _, t, _ in note))
                                    for n, cols, note in rows]

    cons = wb["Consolidated Details"]
    rowof = {k: c["row"] for k, c in prev["cons"].items()}
    for k in keys:
        fl = floors.get(k)
        if not fl or k not in sums:
            continue
        if k not in rowof:  # new floor: insert its row before the next floor up, formulas copied from a one-floor row
            at = min((r for kk, r in rowof.items() if kk > k), default=None)
            at = at or next(r for r in range(4, cons.max_row + 1) if str(cons.cell(r, 2).value).strip().upper() == "TOTAL")
            pat = next((r for r in rowof.values() if re.fullmatch(rf"=SUM\(P{r}:S{r}\)", str(cons[f"X{r}"].value))), None)
            insert_row(cons, at)
            rowof = {kk: r + (r >= at) for kk, r in rowof.items()}
            rowof[k] = at
            if pat:
                pat += pat >= at
                for c in cons[pat][23:]:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        cons.cell(at, c.column, re.sub(rf"(?<=[A-Z]){pat}(?!\d)", str(at), c.value))
            cons.cell(at, 1, 0)
            cons.cell(at, 2, floor_name(k))
            tot = next((r for r in range(at, cons.max_row + 1) if str(cons.cell(r, 2).value).strip().upper() == "TOTAL"), None)
            for c in cons[tot] if tot else []:  # a TOTAL that adds rows one by one (=SUM(X4+X6+...)) gets the new row too
                v, col = c.value, c.column_letter
                if isinstance(v, str) and "+" in v and ":" not in v and f"{col}{at}" not in v:
                    refs = re.findall(r"(?<![A-Z$])([A-Z]{1,3})\d+", v[1:])
                    if refs and set(refs) == {col}:
                        c.value = v[:-1] + f"+{col}{at})" if v.endswith(")") else v + f"+{col}{at}"
            review.append([floor_name(k), "Sizing", "rack", "", "", "", "",
                           "New floor: added a Consolidated row, but no rack is assigned, so fill in its rack and switches."])
        r = rowof[k]
        for c, x in cons_inputs(fl, cons[f"O{r}"].value, sums[k]).items():
            cons[f"{c}{r}"] = x
        count_rows(review, k, fl, prev["cons"].get(k, {}))
    serial = [r for r in sorted(rowof.values()) if isinstance(cons.cell(r, 1).value, int)]
    for i, r in enumerate(serial, 1):  # keep the S.No. column counting 1, 2, 3 after an inserted floor
        cons.cell(r, 1, i)
    for d in drawings:
        for f in d["flags"]:
            review.append([" & ".join(floor_name(k) for k in d["keys"]), "Drawing", "", "", "", "", "", f])
        for f in d["unused"]:
            review.append([" & ".join(floor_name(k) for k in d["keys"]), "Unused", "", "", "", "", "", f])
    idfs = 0
    for ks, sz in prev["groups"]:
        if sz and all(k in rowof for k in ks):
            idfs += 1
            s = lambda cols: sum(num(cons[f"{c}{rowof[k]}"].value) for k in ks for c in cols)
            check_sizing(review, floor_name(min(ks)), s("PQRS"), s("HIJK"), s("MNO"), sz)
    ps = prev["cons"].get(100)
    need = math.ceil(12 * idfs / 48)
    if ps and num(ps["vals"].get("AK")) < need:
        review.append(["SERVER ROOM", "Sizing", "48-port LIU", "", "", ps["vals"].get("AK"), need,
                       f"{idfs} floor racks need {need} fibre panels (48-port LIU); the current matrix has {ps['vals'].get('AK')}."])
    wb.save(out)
    restore_theme(prev_path, out)
    return review, [floor_name(k) for k in keys], rooms_out


def restore_theme(src, out):
    """openpyxl keeps the theme XML but drops what it points at (e.g. a theme texture image), leaving a broken
    link Excel may offer to 'repair'. Copy those parts back from the source workbook."""
    import zipfile
    with zipfile.ZipFile(src) as zs, zipfile.ZipFile(out) as zo:
        have = set(zo.namelist())
        extra = {n: zs.read(n) for n in zs.namelist() if n not in have and (n.startswith("xl/theme/") or n.startswith("xl/media/"))}
        if not extra:
            return
        parts = {n: zo.read(n) for n in zo.namelist()}
    ct = parts["[Content_Types].xml"].decode()
    for ext, mime in (("jpeg", "image/jpeg"), ("jpg", "image/jpeg"), ("png", "image/png"), ("emf", "image/x-emf")):
        if any(n.endswith("." + ext) for n in extra) and f'Extension="{ext}"' not in ct:
            ct = ct.replace("<Default ", f'<Default Extension="{ext}" ContentType="{mime}"/><Default ', 1)
    parts["[Content_Types].xml"] = ct.encode()
    parts.update(extra)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for n, b in parts.items():
            z.writestr(n, b)


def write_review(drawings, review, path):
    """The review list as its own workbook, so the matrix stays exactly in the user's format."""
    wb = openpyxl.Workbook()
    rs = wb.active
    rs.title = "Tally Review"
    rs.append(["Drawing", "Title", "Drawing no.", "Rev", "Floors"])
    for d in drawings:
        rs.append([os.path.basename(d["path"]), d["title"], d["dwg"], d["rev"], ", ".join(floor_name(k) for k in d["keys"])])
    rs.append([])
    plain = {"Type": "Type", "Count": "Count", "Room": "Room", "Drawing": "Drawing", "Sizing": "Equipment", "Carried": "Carried over",
             "New": "New rooms", "Plates": "Wall plates", "Names": "Names", "Unused": "Not in matrix"}
    rs.append(["Floor", "Type", "Room or item", "On legend", "On drawing", "Current matrix", "New matrix", "What to check"])
    for row in review[1:]:
        rs.append([row[0], plain[row[1]]] + row[2:])
    for row in (1, len(drawings) + 3):
        for c in rs[row]:
            c.font = openpyxl.styles.Font(bold=True)
    for col, w in zip("ABCDEFGH", (34, 26, 30, 9, 12, 9, 9, 90)):
        rs.column_dimensions[col].width = w
    rs.auto_filter.ref = f"A{len(drawings) + 3}:H{rs.max_row}"
    ch = wb.create_sheet("Hand changes")  # the audit trail: what the person who checked the plan added or removed
    ch.append(["Drawing", "Action", "Item", "Position on the sheet (x, y)", "Checked by hand"])
    for d in drawings:
        for act, it, x, y in d.get("changes", ()):
            ch.append([os.path.basename(d["path"]), act, it, f"{x:.0f}, {y:.0f}", "yes"])
        for x, y in d.get("ignored", ()):
            ch.append([os.path.basename(d["path"]), "Looked at, not a symbol", "", f"{x:.0f}, {y:.0f}", "yes"])
    if ch.max_row == 1:
        ch.append(["No hand changes: every count is what IMPort found on the drawing."])
    for c in ch[1]:
        c.font = openpyxl.styles.Font(bold=True)
    for col, w in zip("ABCDE", (40, 26, 22, 30, 16)):
        ch.column_dimensions[col].width = w
    wb.save(path)


def review_pdf(drawings, out):
    colors = {"Data": (0, 0, 1), "Telephone": (0, 0.6, 0), "Indoor WiFi": (1, 0.5, 0), "Outdoor WiFi": (1, 0, 0),
              "In-Room WiFi": (0.6, 0, 0.8), "IPTV": (0, 0.6, 0.6), "Digital Signage": (0.8, 0, 0.4), "CO-AX": (0.55, 0.3, 0)}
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


log = logging.getLogger("import")
_WORKERS = []  # reader processes running now, so quitting can end them


def worker_main(argv):
    """One reader process: read one drawing and write it to a file for the program that started it. argv = [pdf, out, known.json]"""
    if len(argv) != 3:  # started with the wrong arguments: stop quietly (a windowless program would show an error box)
        return 2
    pdf, out, kfile = argv
    try:
        with open(kfile, encoding="utf-8") as f:
            known = json.load(f)
        d = read_drawing(pdf, known)
        with open(out, "wb") as f:
            pickle.dump(d, f, protocol=4)
        return 0
    except BaseException as e:  # the parent reads this drawing itself and shows the real reason
        try:
            with open(out + ".err", "w", encoding="utf-8") as f:
                f.write(f"{type(e).__name__}: {e}")
        except OSError:
            pass
        return 1


def worker_cmd():
    """The command that starts a reader: the program itself (installed copy), or this file's module (running from source)."""
    if getattr(sys, "frozen", False):
        return [sys.executable, "--read-one"]
    return [sys.executable, "-c", "import sys, tally; sys.exit(tally.worker_main(sys.argv[1:]))"]


def worker_count(n_files):
    """Readers to run at once: the PC's cores, at most 3 (each holds a big drawing in memory), never more than the files."""
    try:
        want = int(os.environ.get("TALLY_WORKERS", "0"))
    except ValueError:
        want = 0
    return max(1, min(want or (os.cpu_count() or 1), 3, n_files))


def stop_workers():
    for w in list(_WORKERS):
        try:
            w.kill()
        except Exception:
            pass


def read_in_workers(paths, known, say, total):
    """Read several drawings at once in separate processes. -> {path: drawing} for the ones that worked; anything that
    fails is simply read by the caller afterwards, one by one, so a problem here only costs time."""
    n = worker_count(len(paths))
    if n < 2 or len(paths) < 2:
        return {}
    tmp = tempfile.mkdtemp(prefix="tally_w_")
    kfile = os.path.join(tmp, "known.json")
    with open(kfile, "w", encoding="utf-8") as f:
        json.dump(known, f)
    env = {k: v for k, v in os.environ.items() if not k.startswith("_PYI") and k != "_MEIPASS2"}
    env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"  # a copy of IMPort started by IMPort is its own program, not part of this one
    here = os.path.dirname(os.path.abspath(__file__))
    todo, running, done = list(enumerate(paths)), [], {}
    t0 = time.time()
    try:
        while todo or running:
            while todo and len(running) < n:
                i, p = todo.pop(0)
                out = os.path.join(tmp, f"{i}.pkl")
                say(len(done), total, f"Reading {os.path.basename(p)}")
                try:
                    w = subprocess.Popen(worker_cmd() + [p, out, kfile], cwd=here, env=env, stdin=subprocess.DEVNULL,
                                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, creationflags=0x08000000)
                except OSError as e:
                    log.warning("could not start a reader for %s: %s", os.path.basename(p), e)
                    continue
                _WORKERS.append(w)
                running.append((w, p, out, time.time()))
            time.sleep(0.25)
            for item in list(running):
                w, p, out, t1 = item
                late = time.time() - t1 > 900
                if w.poll() is None and not late:
                    continue
                if late:
                    w.kill()
                running.remove(item)
                if w in _WORKERS:
                    _WORKERS.remove(w)
                ok = w.returncode == 0 and os.path.exists(out)
                if ok:
                    try:
                        with open(out, "rb") as f:
                            done[p] = pickle.load(f)
                    except Exception as e:
                        ok = False
                        log.warning("could not load the reader's result for %s: %s", os.path.basename(p), e)
                if not ok:
                    log.warning("reader failed on %s (code %s), reading it here instead", os.path.basename(p), w.returncode)
                if running:  # move the bar on without changing which file is shown as being read
                    say(len(done), total, f"Reading {os.path.basename(running[-1][1])}")
    finally:
        stop_workers()
        import shutil
        shutil.rmtree(tmp, ignore_errors=True)
    log.info("read %d of %d drawings in %d readers, %.0f s", len(done), len(paths), n, time.time() - t0)
    return done


def analyse(pdfdir, previous=None, progress=None):
    """Read every drawing -> (drawings, errors, known). Nothing is written yet: the check screen comes first."""
    say = progress or (lambda i, n, m: None)
    paths = sorted(glob.glob(os.path.join(pdfdir, "**", "*.pdf"), recursive=True))
    total = len(paths) + 2
    drawings, errors = [], []
    known = {k: [n for n, _ in f["rows"]] for k, f in read_previous(previous)["floors"].items()} if previous else {}
    t0 = time.time()
    got = read_in_workers(paths, known, say, total) if len(paths) > 1 else {}
    for i, p in enumerate(paths):
        if p in got:
            drawings.append(got[p])
            continue
        say(i, total, f"Reading {os.path.basename(p)}")
        try:
            drawings.append(read_drawing(p, known))
        except Exception as e:  # one bad sheet shouldn't sink the rest; it is reported
            errors.append(f"{os.path.basename(p)}: couldn't read this drawing, {e}")
            log.warning("could not read %s: %s", os.path.basename(p), e)
    log.info("read %d drawings in %.0f s (%d by readers)", len(paths), time.time() - t0, len(got))
    drawings, unplaced = resolve_floors(drawings, known, lambda d, k: read_drawing(d["path"], known, force=[k]))
    errors += unplaced
    if not drawings:
        raise SystemExit("None of the drawings could be read: " + "; ".join(errors) if errors else "No PDF drawings were found.")
    return drawings, errors, known


def finish(drawings, errors, out, previous=None, progress=None, total=None):
    """Write OUT, OUT_review.xlsx and OUT_review.pdf from the checked drawings."""
    if previous and os.path.abspath(previous) == os.path.abspath(out):
        raise SystemExit("That's your current matrix file. Choose a different name for the new one.")
    n = len(drawings) if total is None else total
    say = progress or (lambda i, n, m: None)
    for d in drawings:
        d["flags"] = [f"{os.path.basename(d['path'])}: {f}" for f in d["flags"]]
        d["unused"] = [f"{os.path.basename(d['path'])}: {f}" for f in d["unused"]]
    drawings[0]["flags"] += [f"{e} (this drawing was skipped)" for e in errors]
    say(n, n + 2, "Writing the Excel")
    review, floors, rooms = update(drawings, previous, out) if previous else build(drawings, None, out)
    review_xlsx = os.path.splitext(out)[0] + "_review.xlsx"
    write_review(drawings, review, review_xlsx)
    pdf = os.path.splitext(out)[0] + "_review.pdf"
    say(n + 1, n + 2, "Drawing the review PDF")
    review_pdf(drawings, pdf)
    say(n + 2, n + 2, "Done")
    return dict(out=out, pdf=pdf, review_xlsx=review_xlsx, review=review, skipped=errors, floors=floors, rooms=rooms,
                project=next((d["project"] for d in drawings if d["project"]), ""),
                drawings=[dict(file=os.path.basename(d["path"]), title=d["title"], dwg=d["dwg"], rev=d["rev"],
                               floors=[floor_name(k) for k in d["keys"]], changes=len(d.get("changes", ()))) for d in drawings])


def run(pdfdir, out, previous=None, progress=None):
    """Build OUT and OUT_review.pdf in one go (no check screen); progress(step, total, message) is called as work proceeds."""
    if previous and os.path.abspath(previous) == os.path.abspath(out):
        raise SystemExit("That's your current matrix file. Choose a different name for the new one.")
    drawings, errors, _ = analyse(pdfdir, previous, progress)
    return finish(drawings, errors, out, previous, progress)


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
    if a and a[0] == "--read-one":
        sys.exit(worker_main(a[1:]))
    if a and a[0] == "diff" and len(a) == 3:
        diff(a[1], a[2])
    elif len(a) in (2, 4) and (len(a) == 2 or a[2] == "--previous"):
        r = run(a[0], a[1], a[3] if len(a) == 4 else None, lambda i, n, m: print(f"[{i}/{n}] {m}"))
        print(f"wrote {r['out']}, {r['review_xlsx']} ({len(r['review']) - 1} rows to check) and {r['pdf']}")
        for e in r["skipped"]:
            print("SKIPPED", e)
    else:
        print(__doc__)
