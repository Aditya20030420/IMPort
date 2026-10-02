# PRD: ICT Drawing Tally → Passive Port Matrix

**Owner:** IMPCE Consultants · **Status:** v0.2 (v1 + v2 built) · **Reference project:** Courtyard by Marriott, Rajnagar, Ghaziabad

## 1. Problem
For every hotel/commercial project, IMPCE produces ICT layout PDFs (one per floor) and then hand-builds an Excel "Passive Port Matrix" (per-floor outlet lists, a consolidated sheet, and derived rack/switch/patch-panel/cord quantities). The hand transcription is slow and error-prone. On the Ghaziabad project the matrix was already out of step with the R3 drawings (e.g. Service/4th floor: drawing 50 data / 47 telephone vs matrix 33 / 29), and the drawing set itself has internal mismatches (legend vs symbols drawn) that nobody caught.

## 2. Goal
Drop in a folder of ICT layout PDFs and get back the port matrix workbook, in IMPCE's existing format, with counts taken from the drawings and every discrepancy flagged, in minutes instead of days.

**Non-goals (v1):** editing drawings, reading non-IMPCE drawing formats, CCTV camera/ACS layout (separate drawings), pricing/BOQ, a web UI.

## 3. Users
- **ICT designer / estimator (primary):** runs the tool after each drawing revision, reviews the flagged items, hands the matrix to procurement or the client.
- **Reviewer (Checked-by):** reads only the reconciliation sheet to see what changed since the last matrix.

## 4. Inputs and outputs
**Input:** folder of single-page vector PDFs, IMPCE title block and legend table (Symbol / Description / Qty); optionally the previous matrix (`--previous`) to carry manual columns from.
**Output** (the uploaded files are never modified):
1. With an old matrix: a copy of **that exact workbook** with only the count cells updated. Sheets, rows, merges, formulas, styles and any extra cells stay as they were. Rooms or floors that are new on the drawings get rows / a sheet inserted in the same style, and totals are extended to include them.
2. Without one (new project): a workbook laid out from `template.xlsx` (IMPCE's format).
3. `<out>_review.xlsx`: the check list (drawing register, per floor and item legend / drawing / old / new, room and equipment flags), kept out of the matrix itself.
4. `<out>_review.pdf`: every drawing with a line from each outlet to the room it was counted in.

## 5. Functional requirements

| # | Requirement | Phase |
|---|---|---|
| F1 | Read legend (description → qty) from each sheet regardless of page rotation/layout | v1 ✅ |
| F2 | Map descriptions to matrix columns: Data, Digital Signage, IPTV, Telephone, In-Room Wi-Fi, Indoor Wi-Fi, Outdoor Wi-Fi, CO-AX | v1 ✅ |
| F3 | Independently count D / TEL / WIFI / DS symbol labels on the plan and flag legend≠plan | v1 ✅ |
| F4 | Map each PDF to its matrix sheet(s) (one typical 6th/7th sheet → two floors) | v1 ✅ |
| F5 | Write to Consolidated only; preserve non-drawing inputs (CCTV, ACS, plates, risers, racks, switches, fibre) | v1 ✅ |
| F6 | Guest floors: bed-side phones = legend telephone total − existing common-area count | v1 ✅ (assumption, flagged) |
| F7 | Per-floor sheets rebuilt by room: each symbol assigned to nearest room label, rows flagged "auto-assigned" | v2 ✅ (review PDF instead of per-row flag) |
| F8 | Guest-floor sheets generated (per-room rows from room count + typical room) | v2 ✅ (rooms found on plan, suites detected) |
| F9 | Recompute rack/switch/patch-panel selection (not just carry over) from port counts and rules | v2 ✅ (computed when absent, validated when carried) |
| F10 | Floor names / drawing numbers read from title block instead of filename keywords | v2 ✅ |
| F11 | Revision diff: compare two runs, show what changed between drawing revisions | v3 ✅ |
| F12 | Count symbols by drawn-symbol geometry (not text labels) for legends without text tags; CCTV/ACS/panic | v3 ✅ for untagged legend symbols (co-ax, RG6), matched at any scale/rotation; CCTV/ACS/panic not built (no columns fed from these drawings) |

## 6. Rules and assumptions (confirm with IMPCE)
- The **symbols drawn on the plan are the source of truth**; the legend qty is a cross-check (decided by IMPCE). Symbols without a text tag (co-ax) can't be counted from the plan, so they use the legend qty, flagged.
- Plan symbols are matched to legend rows by tag text + colour (indoor WIFI is black, outdoor red). Grey text is the architect's layer and never counts.
- Guest floors: the most common size of each tag (TEL / IPTV / WAP) is the guest-room block; other sizes are public areas (lobby phones, gym TVs). Bed-side phones = guest-room TELs; common = legend total − bed-side.
- Guest rooms: each bedside phone takes one TV, suites a second (global min-distance assignment). Rooms are numbered clockwise from the top-left; if the previous matrix has the same room count, its room names are reused.
- CO-AX per room follows IPTV, guest rooms first, capped at the legend qty.
- Wall plates: carried when a room's outlets are unchanged, else copied from a previous room with the same outlet mix, else estimated (ports ÷ 2 dual, remainder single) and flagged.
- Switches / racks / LIU: IMPCE's previous choice is kept and only checked for capacity; computed by rule (fill 48-port, remainder ≤ 24 on a 24-port; smallest rack with 2U spare) only where there is no previous value.
- Existing matrix formulas define the derivation rules (PoE = Wi-Fi + CCTV + DS…; panels = ROUNDUP(voice/24 × 2) + ROUNDUP(data/24); 10% spare).

## 7. Success metrics
- Legend parse: 100% of legend rows read on the reference set (9/9 sheets ✅ at v0).
- Zero silent discrepancies: every legend≠plan or legend≠matrix difference appears in the report.
- Time to a reviewed matrix: < 30 min per project vs. current multi-day manual effort (to validate).
- v2: ≥ 90% of symbols land in the correct room on a hand-checked floor.

## 8. Risks
| Risk | Mitigation |
|---|---|
| Drawing set with different legend layout/symbol tags | Reject loudly per file ("legend not found") rather than guess; tested on 1 project so far — collect 2–3 more |
| Legend itself wrong (seen: 6th/7th phone 32 vs 31 drawn; 8th floor gym data missing from legend) | Flag, use the plan count, require human sign-off |
| Room-name text is fragmented in PDFs | Nearest-label heuristic; review PDF draws every outlet → room link. Known miss: nearest label ignores walls (open-office desks near the board room land in BOARD ROOM) |
| Assumption errors on phone split | Listed in §6; surfaced in report notes |

## 9. Open questions
1. Is the legend or the drawn symbol authoritative when they disagree? *(decided: the drawing)*
2. Should the tool overwrite the matrix in place (version-controlled) or always write a new file? *(assumed: always a new file; overwriting `--previous` is refused)*
3. Are guest-room phone/bathroom phone splits standard across Marriott brands?
4. Do CCTV, ACS and panic points ever appear in an ICT-layout legend (future projects), or always in separate drawings?
5. Who owns the final matrix sign-off (Checked-by A.G.)?

## 10. Current state
`tally.py` (PyMuPDF, openpyxl, numpy, scipy) implements F1–F11; `test_tally.py` holds the rule checks and an end-to-end check against the Ghaziabad set.

    python tally.py DRAWINGS_DIR OUT.xlsx [--previous OLD.xlsx]
    python tally.py diff OLD.xlsx NEW.xlsx
    python tally.py                      # file pickers

Reference run (9 drawings + V1.0 matrix, ~15 s): 5th/6th/7th floors 29 rooms / 4 suites and 8th floor 19 rooms / 2 suites, matching the manual matrix; guest-floor phone split 2+29 and 3+19 matches; Service floor updated to the R3 legend (50 data / 47 tel); Basement 2 and Terrace carried (no drawing); First floor added without an IDF (flagged).
