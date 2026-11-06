# IMPort

**by IMPCE Consultants.** IMPort counts the ICT outlets on IMPCE floor-plan drawings and fills them into the passive port matrix Excel.

Give it the floor-plan PDFs and the current matrix. It counts every data, telephone, Wi-Fi, IPTV, signage and co-ax point drawn on each plan. Then it hands back **the same workbook** with only the counts updated: your sheets, formulas and formatting stay as they are. It also lists everything worth a second look, and makes a review PDF that draws a line from each outlet to the room it was counted in.

Everything runs on your own PC. Drawings never leave the machine.

## Using it

1. Download `IMPort.exe` from the [latest release](https://github.com/Aditya20030420/IMPort-releases/releases/latest) and double-click it. It opens in your browser at <http://127.0.0.1:5005>.
2. Add the drawings: PDFs, a folder, or a `.zip` / `.rar`. Use one PDF per floor.
3. Add the current matrix (optional): the Excel you want updated. CCTV, wall plates, racks and switches are kept from it. Leave it out for a new project.
4. Click **Count drawings**, then download:
   - **Port matrix**: your Excel with the counts filled in
   - **Check list** (`*_review.xlsx`): changed counts, rooms it wasn't sure about, legend vs drawing mismatches
   - **Review PDF** (`*_review.pdf`): each outlet linked to its room

Keep the black window open while you use the app, and close it to stop. Windows may warn about an "unknown publisher" because the exe isn't code-signed: click **More info → Run anyway**.

### Updates

IMPort checks for a newer version when it starts, and every 6 hours while it is open. When there is one, a bar appears at the top of the page: click **Update now**. It downloads the new `IMPort.exe`, checks it against the checksum GitHub recorded for the release, replaces itself and restarts. Nothing else is sent: only the version number is asked for. If the PC is offline it simply carries on.

### Publishing a new version

The code repo is private, so releases go in a separate **public** repo, `Aditya20030420/IMPort-releases`, that holds only the exe.

1. Change `VERSION` in `updater.py` (for example `"1.5"`), commit and push.
2. `python build_exe.py`
3. In `IMPort-releases`: **Releases → Draft a new release**. The tag must be `v` plus the version (`v1.5`). Attach `dist\IMPort.exe` and publish.

Running copies pick it up on their next check.

## How it counts

- **The plan is the truth.** It counts symbol tags (`D`, `TEL`, `WIFI`, `DS`, `IPTV`, `WAP`) and matches them to legend rows by tag and colour. Symbols with no text tag, like co-ax, are found by their drawn shape: each one is matched against the legend's copy, at any size or rotation. The legend quantity is only a cross-check, and any mismatch is flagged.
- **Rooms.** Each outlet goes to the nearest room label. Guest rooms are found from the bedside phones: TVs are paired to phones, and rooms are numbered clockwise, keeping the current matrix's room names where the count matches.
- **Your workbook, not a copy of it.** It updates count cells in place. A room or floor that is new on the drawings gets a row or sheet inserted in the same style, and totals are extended to include it. Without a current matrix it starts from `template.xlsx` (IMPCE's format).

[PRD.md](PRD.md) has the full rules and requirements.

## Running from source

Needs Python 3.11+ on Windows (archives are opened with Windows' built-in `tar.exe`).

```bash
pip install -r requirements.txt
python app.py
```

`Tally.bat` does the same with a double-click. There's also a command line:

```bash
python tally.py <drawings-folder> <out.xlsx> [--previous <old-matrix.xlsx>]
python tally.py diff <old.xlsx> <new.xlsx>
```

## Building the exe

```bash
python build_exe.py
```

This builds `dist\IMPort.exe` inside a private virtualenv (`.venv-build`) that holds only this app's dependencies, which keeps the exe around 68 MB. `--if-changed` skips the build when no source file is newer than the exe.

## Tests

```bash
python test_tally.py
```

These are rule checks, plus checks that the local server rejects cross-site requests and cleans up old runs. Set `TALLY_DRAWINGS` (PDF folder) and `TALLY_PREVIOUS` (reference matrix) to also run a full end-to-end tally against a known drawing set.

## Files

| | |
|---|---|
| `tally.py` | Reads the drawings, counts outlets, assigns rooms, writes the Excel and the review files |
| `app.py` | Local web server (Flask, 127.0.0.1 only) |
| `ui.html` | The browser interface |
| `template.xlsx` | Blank IMPCE port matrix, used when there's no current matrix |
| `build_exe.py` | Builds `IMPort.exe` |
| `fonts/`, `brand/` | Bundled fonts (Inter, Sora; SIL Open Font License) and logo files |

## Privacy

- The server listens only on `127.0.0.1`, so nobody else on the network can reach it.
- It accepts requests only from its own page.
- The only thing it asks the internet for is the newest version number (and the new exe when you click **Update now**). Drawings and matrices never leave the PC, and the page itself loads nothing from outside.
- Uploaded files are copied to a temp folder and processed there. The originals are never changed. Copies from earlier runs are deleted when the app starts and whenever a new count begins.
