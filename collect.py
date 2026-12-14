"""Compare returned Projectoverzicht files with what was sent (step 2: collect).

What was sent is rebuilt from the monitor with generate.py's logic, so the monitor
must be unchanged since the files went out. Nothing is written unless --out is given.

Usage:
    python collect.py --monitor <monitor.xlsx> --returned input/
    python collect.py --monitor <monitor.xlsx> --returned input/ --out "input/Wijzigingen najaar 2026.xlsx"

With --out, an existing change list is kept: lines already in it (same gemeente, Nr.
and field) keep their Besluit, and only new lines are appended.
"""

import argparse
import datetime as dt
import re
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo

from generate import build_row, read_projects
from layout import COLUMNS, FIRST_DATA_ROW, HEADER_ROW, SHEET_TITLE

FILE_RE = re.compile(r"Projectoverzicht (?P<round>.+?) - (?P<gemeente>.+?)\.xlsx$")
HEADERS = ["Gemeente", "Nr.", "Projectnaam", "Veld", "Verzonden", "Teruggestuurd",
           "Rood gemarkeerd", "Twijfel", "Besluit"]
# Returned file names sometimes differ from the monitor's Gemeente value.
GEMEENTE_ALIASES = {"Dalfsen tm": "Dalfsen"}


def same(a, b):
    if a in (None, "") and b in (None, ""):
        return True
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) < 1e-9
    if isinstance(a, dt.datetime) and isinstance(b, dt.datetime):
        return a == b
    return a == b


def reddish(color):
    """True for any red shade (FF0000, dark red C00000, ...) given as an explicit RGB colour."""
    if color is None or color.type != "rgb" or not isinstance(color.rgb, str):
        return False
    r, g, b = (int(color.rgb[-6:][i:i + 2], 16) for i in (0, 2, 4))
    return r >= 0x99 and g < 0x60 and b < 0x60


def is_red(cell):
    """Municipalities mark changes with red text or a red fill."""
    fill = cell.fill
    return reddish(cell.font.color if cell.font else None) or (
        fill is not None and fill.fill_type == "solid" and reddish(fill.fgColor))


def read_returned(path):
    """Return ({Nr.: [cells]}, anomalies) for one returned file."""
    wb = openpyxl.load_workbook(path)
    anomalies = []
    if SHEET_TITLE not in wb.sheetnames:
        return {}, [f"sheet '{SHEET_TITLE}' missing (sheets: {wb.sheetnames})"]
    ws = wb[SHEET_TITLE]
    headers = [c.value for c in ws[HEADER_ROW]][:len(COLUMNS)]
    if headers != [c.header for c in COLUMNS]:
        anomalies.append("column headers differ from what was sent")
    extra = [c.value for c in ws[HEADER_ROW][len(COLUMNS):] if c.value not in (None, "")]
    if extra:
        anomalies.append(f"extra columns: {extra}")
    rows = {}
    for r in range(FIRST_DATA_ROW, ws.max_row + 1):
        cells = list(ws[r])[:len(COLUMNS)]
        if all(c.value in (None, "") for c in cells):
            continue
        nr = cells[0].value
        if nr in (None, ""):
            anomalies.append(f"row {r}: no Nr. (new project?) — {[c.value for c in cells[:4]]}")
            continue
        rows[nr] = cells
    return rows, anomalies


def diff(projects, returned_dir):
    changes, anomalies = [], []
    for path in sorted(returned_dir.glob("Projectoverzicht *.xlsx")):
        m = FILE_RE.search(path.name)
        if not m or path.name.startswith("~$"):
            continue
        gemeente = GEMEENTE_ALIASES.get(m["gemeente"], m["gemeente"])
        sent = {p["ID"]: build_row(p) for p in projects if p["Gemeente"] == gemeente}
        if not sent:
            anomalies.append((gemeente, f"{path.name}: no active projects for '{gemeente}' in monitor"))
            continue
        got, file_anomalies = read_returned(path)
        anomalies += [(gemeente, a) for a in file_anomalies]
        for nr in sent.keys() - got.keys():
            anomalies.append((gemeente, f"project {nr} missing from returned file"))
        for nr in got.keys() - sent.keys():
            anomalies.append((gemeente, f"project {nr} in returned file but not sent"))
        for nr in sorted(sent.keys() & got.keys()):
            name = sent[nr][1]
            for i, col in enumerate(COLUMNS):
                old, cell = sent[nr][i], got[nr][i]
                red = is_red(cell)
                if not same(old, cell.value) or red:
                    changes.append({"Gemeente": gemeente, "Nr.": nr, "Projectnaam": name,
                                    "Veld": col.header, "Verzonden": old,
                                    "Teruggestuurd": cell.value,
                                    "Rood gemarkeerd": "ja" if red else "nee",
                                    "_unchanged": same(old, cell.value), "_fmt": col.fmt})
    changes.sort(key=lambda c: (c["Gemeente"], c["Nr."],
                                [x.header for x in COLUMNS].index(c["Veld"])))
    return changes, anomalies


def write_changes(out_path, changes):
    """Merge changes into out_path, keyed on (gemeente, Nr., field).

    New keys are appended. Existing lines keep their Besluit; if the returned value or
    red marking differs (e.g. a municipality sent a corrected file), those cells are
    updated and a note is put in front of Twijfel. Lines whose change disappeared are
    flagged, not deleted. Returns (appended, updated, vanished) counts.
    """
    if out_path.exists():
        wb = openpyxl.load_workbook(out_path)
        ws = wb.active
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Wijzigingen"
        ws.append(HEADERS)
    existing = {(ws.cell(r, 1).value, ws.cell(r, 2).value, ws.cell(r, 4).value): r
                for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value}
    current = {(c["Gemeente"], c["Nr."], c["Veld"]): c for c in changes}
    flag = PatternFill("solid", fgColor="FFF2CC")
    updated = vanished = 0

    def note(r, text):
        old = ws.cell(r, 8).value
        if old and text in old:
            return
        ws.cell(r, 8).value = f"{text} {old}" if old else text
        ws.cell(r, 8).fill = flag

    for key, r in existing.items():
        c = current.get(key)
        if c is None:
            note(r, "NO LONGER A CHANGE in the latest returned file.")
            vanished += 1
            continue
        was_value, was_red = ws.cell(r, 6).value, ws.cell(r, 7).value
        if not same(was_value, c["Teruggestuurd"]):
            ws.cell(r, 6).value = c["Teruggestuurd"]
            note(r, f"UPDATED: corrected file now says {c['Teruggestuurd']!r} (was {was_value!r}); re-check Besluit.")
            updated += 1
        if was_red != c["Rood gemarkeerd"]:
            ws.cell(r, 7).value = c["Rood gemarkeerd"]
            updated += 1
            twijfel = ws.cell(r, 8).value or ""
            if c["Rood gemarkeerd"] == "ja" and twijfel.strip().startswith("Not marked red"):
                rest = twijfel.strip()[len("Not marked red."):].strip()
                ws.cell(r, 8).value = rest or None
                if not rest:
                    ws.cell(r, 8).fill = PatternFill()

    new = [c for k, c in current.items() if k not in existing]
    for c in new:
        twijfel = "Marked red but value unchanged." if c["_unchanged"] else (
            "Not marked red." if c["Rood gemarkeerd"] == "nee" else None)
        ws.append([c[h] for h in HEADERS[:7]] + [twijfel, None])
        r = ws.max_row
        for col in (5, 6):
            if c["_fmt"] != "General":
                ws.cell(r, col).number_format = c["_fmt"]
        if twijfel:
            ws.cell(r, 8).fill = flag

    # Keep lines ordered by gemeente, project, column order (values, formats and flags move along).
    order = [c.header for c in COLUMNS]
    lines = [[(ws.cell(r, i).value, ws.cell(r, i).number_format, ws.cell(r, i).fill.fill_type == "solid")
              for i in range(1, len(HEADERS) + 1)] for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value]
    lines.sort(key=lambda l: (l[0][0], l[1][0], order.index(l[3][0]) if l[3][0] in order else 99))
    for r, line in enumerate(lines, start=2):
        for i, (value, number_format, flagged) in enumerate(line, start=1):
            cell = ws.cell(r, i)
            cell.value = value          # ws.cell(r, i, None) would leave the old value in place
            cell.number_format = number_format
            cell.fill = flag if flagged else PatternFill()
    for t in list(ws.tables):
        del ws.tables[t]
    table = Table(displayName="Wijzigingen", ref=f"A1:I{ws.max_row}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)
    ws.freeze_panes = "A2"
    wb.save(out_path)
    return len(new), updated, vanished


def fmt(v):
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m")
    return repr(v)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--monitor", required=True, type=Path)
    ap.add_argument("--returned", required=True, type=Path)
    ap.add_argument("--out", type=Path)
    args = ap.parse_args()

    changes, anomalies = diff(read_projects(args.monitor), args.returned)
    for c in changes:
        mark = "RED" if c["Rood gemarkeerd"] == "ja" else "   "
        print(f"{c['Gemeente']:<16} {c['Nr.']:>4} {mark} {c['Veld']:<22} "
              f"{fmt(c['Verzonden'])} -> {fmt(c['Teruggestuurd'])}")
    for g, a in anomalies:
        print(f"!! {g}: {a}")
    print(f"{len(changes)} lines, {len(anomalies)} anomalies")
    if args.out:
        new, updated, vanished = write_changes(args.out, changes)
        print(f"{args.out}: {new} lines appended, {updated} cells updated, {vanished} lines no longer a change")


if __name__ == "__main__":
    main()
