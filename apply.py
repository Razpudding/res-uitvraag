"""Write reviewed changes from the change list into a copy of the monitor (step 4: apply).

The monitor is never round-tripped through openpyxl (that would drop slicers, pivots
and data-validation extensions). Instead the .xlsx is copied zip member by zip member,
and only the XML of the data sheet is edited, cell by cell. workbook.xml gets
fullCalcOnLoad so Excel recalculates every formula on open. Formatting is not touched
beyond giving inserted cells a style; traceability comes from the log file.

Safety checks, per line: the monitor cell must still hold the value that was sent,
a formula is never overwritten, and derived columns (DERIVED) are never written.
Any failed check aborts without writing.

Besluit (decision) values understood:
    empty, "ok to accept", "accept", "trim ..."     -> write the returned value
    "... monitor value ..."                         -> write the returned value (normalised)
    "ignore", "... remain ...", "keep formula"      -> skip
    "Use 'X'"                                       -> write X
    "set <Veld> = <value>"                          -> write <value> to <Veld> of the same project
Returned values are normalised: strings stripped; STATUS RES mapped to the monitor's
label by its leading phase number (e.g. 5 -> "5 Subsidiebeschiking en bouw").

Usage:
    python apply.py --monitor <monitor.xlsx> --changes <Wijzigingen.xlsx> --out <new.xlsx> [--dry-run]
"""

import argparse
import datetime as dt
import re
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

from collect import same
from generate import MONITOR_FIRST_DATA_ROW, MONITOR_SHEET, monitor_columns
from layout import COLUMNS

SOURCE = {c.header: c.source for c in COLUMNS}
SOURCE.setdefault("Oppervlak zonnepark", "Oppervlak zonnepark")
# Monitor columns that are always calculated. They are never written from a change list,
# even where someone typed a value over the formula.
# (Vermogen / Productie / Vollasturen are not here: they are inputs in most rows.)
DERIVED = ["Slaagkans", "Prognose_GWh", "Energie", "Prognose_productie",
           "Besparing_CO2 (kton)", "Elektriciteit"]
STATUS_RANGE = ("Status", "D18:D24")
EXCEL_EPOCH = dt.datetime(1899, 12, 30)


# --- Decisions -----------------------------------------------------------------
def resolve(besluit, returned, veld):
    """Return (action, veld, value): action is 'write' or 'skip'."""
    b = (besluit or "").strip()
    low = b.lower().rstrip(".")
    if low in ("", "ok to accept", "accept") or low.startswith("trim") or "monitor value" in low:
        return "write", veld, returned
    if low == "ignore" or "remain" in low or low == "keep formula":
        return "skip", veld, None
    if m := re.fullmatch(r"use ['\"](.+)['\"]", b, re.I):
        return "write", veld, m[1]
    if m := re.fullmatch(r"set (.+?)\s*=\s*(.+)", b, re.I):
        value = m[2].strip()
        try:
            value = float(value) if "." in value else int(value)
        except ValueError:
            pass
        return "write", m[1].strip(), value
    raise SystemExit(f"Unknown Besluit {besluit!r} — make it one of the forms in apply.py's docstring")


def normalise(veld, value, statuses):
    if isinstance(value, str):
        value = value.strip()
    if veld == "STATUS RES" and value not in (None, ""):
        m = re.match(r"\s*(\d)", str(value))
        matches = [s for s in statuses if m and s.startswith(m[1] + " ")]
        if len(matches) != 1:
            raise SystemExit(f"Cannot map status {value!r} to one of {statuses}")
        value = matches[0]
    return value


# --- Sheet XML editing ---------------------------------------------------------
def cell_xml(ref, style, value):
    s = f' s="{style}"' if style else ""
    if value in (None, ""):
        return f'<c r="{ref}"{s}/>'
    if isinstance(value, dt.datetime):
        value = (value - EXCEL_EPOCH).days
    if isinstance(value, bool):
        raise SystemExit(f"{ref}: booleans not supported")
    if isinstance(value, (int, float)):
        return f'<c r="{ref}"{s}><v>{value!r}</v></c>'
    text = escape(str(value))
    return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>'


CELL_RE = re.compile(r'<c r="([A-Z]+)(\d+)"[^>]*?(?:/>|>.*?</c>)', re.S)


def set_cell(xml, ref, style, value):
    col, row = re.fullmatch(r"([A-Z]+)(\d+)", ref).groups()
    new = cell_xml(ref, style, value)
    existing = re.search(rf'<c r="{ref}"[^>]*?(?:/>|>.*?</c>)', xml, re.S)
    if existing:
        return xml[:existing.start()] + new + xml[existing.end():]
    rowm = re.search(rf'<row r="{row}"[^>]*?(?:/>|>(.*?)</row>)', xml, re.S)
    if not rowm or rowm.group(0).endswith("/>"):
        raise SystemExit(f"{ref}: row {row} missing or empty in sheet XML; not handled")
    target = column_index_from_string(col)
    insert_at = rowm.end() - len("</row>")
    for m in CELL_RE.finditer(xml, rowm.start(1), rowm.end(1)):
        if column_index_from_string(m[1]) > target:
            insert_at = m.start()
            break
    return xml[:insert_at] + new + xml[insert_at:]


def style_of(xml, ref):
    m = re.search(rf'<c r="{ref}"(?: s="(\d+)")?', xml)
    return m[1] if m else None


def borrowed_style(xml, ws, ref, want_date):
    """Style of the nearest cell in the same column (a date-formatted one if want_date)."""
    col, r = re.fullmatch(r"([A-Z]+)(\d+)", ref).groups()
    c, r = column_index_from_string(col), int(r)
    for dr in range(1, 200):
        for rr in (r - dr, r + dr):
            if rr < MONITOR_FIRST_DATA_ROW or rr > ws.max_row:
                continue
            fmt = ws.cell(rr, c).number_format.lower()
            if want_date and not ("m" in fmt and "y" in fmt):
                continue
            if cand := style_of(xml, f"{col}{rr}"):
                return cand
    return None


# --- Main ----------------------------------------------------------------------
def plan_changes(path, ws, wv, cols, rows, statuses, problems):
    plan = []
    lines = openpyxl.load_workbook(path).active.iter_rows(min_row=2, values_only=True)
    for gemeente, nr, naam, veld, sent, returned, _red, _twijfel, besluit, *_ in lines:
        if not gemeente:
            continue
        action, target, value = resolve(besluit, returned, veld)
        entry = dict(Gemeente=gemeente, Nr=nr, Projectnaam=naam, Veld=target, Besluit=besluit,
                     Cel=None, Voor=None, Na=None, Resultaat=None)
        plan.append(entry)
        if action == "skip":
            entry["Resultaat"] = "overgeslagen (besluit)"
            continue
        r, c = rows[nr], cols[SOURCE[target]]
        ref = f"{get_column_letter(c)}{r}"
        entry.update(Cel=ref, Voor=wv.cell(r, c).value, Na=normalise(target, value, statuses))
        if SOURCE[target] in DERIVED:
            problems.append(f"{gemeente} {nr} {target} {ref}: derived column, never written "
                            "(set Besluit to 'keep formula' or 'ignore')")
            continue
        if ws.cell(r, c).data_type == "f":
            problems.append(f"{gemeente} {nr} {target} {ref}: is a formula ({ws.cell(r, c).value}); not overwritten")
            continue
        if target == veld:
            now = entry["Voor"].strip() if isinstance(entry["Voor"], str) else entry["Voor"]
            if not same(now, sent):
                problems.append(f"{gemeente} {nr} {veld} {ref}: monitor has {now!r}, but {sent!r} was sent")
                continue
        entry["Resultaat"] = "geschreven"
    return plan


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--monitor", required=True, type=Path)
    ap.add_argument("--changes", required=True, type=Path)
    ap.add_argument("--out", required=True, type=Path)
    ap.add_argument("--log", type=Path, help="default: <out> with ' - log.xlsx'")
    ap.add_argument("--dry-run", action="store_true")
    args = ap.parse_args()
    if args.out.resolve() == args.monitor.resolve():
        raise SystemExit("--out must differ from --monitor; the original is never overwritten")
    log_path = args.log or args.out.with_name(args.out.stem + " - log.xlsx")

    wbf = openpyxl.load_workbook(args.monitor)                 # formulas / number formats
    wbv = openpyxl.load_workbook(args.monitor, data_only=True)  # cached values
    ws, wv = wbf[MONITOR_SHEET], wbv[MONITOR_SHEET]
    cols = monitor_columns(ws)
    statuses = [c.value for row in wbv[STATUS_RANGE[0]][STATUS_RANGE[1]] for c in row if c.value]
    rows = {}
    for r in range(MONITOR_FIRST_DATA_ROW, ws.max_row + 1):
        pid = wv.cell(r, cols["ID"]).value
        if isinstance(pid, (int, float)):
            if pid in rows:
                raise SystemExit(f"Duplicate ID {pid} in monitor")
            rows[pid] = r

    problems = []
    plan = plan_changes(args.changes, ws, wv, cols, rows, statuses, problems)

    for e in plan:
        print(f"{e['Gemeente']:<16}{e['Nr']:>4} {e['Veld']:<22} {e['Cel'] or '':<6} "
              f"{e['Resultaat'] or 'PROBLEM':<23} {e['Voor']!r} -> {e['Na']!r}")
    if problems:
        print("\n".join("!! " + p for p in problems))
        raise SystemExit("Aborted, nothing written.")
    todo = [e for e in plan if e["Resultaat"] == "geschreven"]
    print(f"{len(todo)} cells to write, {len(plan) - len(todo)} lines skipped")
    if args.dry_run:
        return

    # Locate the data sheet's XML part.
    with zipfile.ZipFile(args.monitor) as z:
        wbxml = z.read("xl/workbook.xml").decode()
        rels = z.read("xl/_rels/workbook.xml.rels").decode()
        sheet_name = escape(MONITOR_SHEET, {"'": "&apos;"})
        rid = re.search(rf'<sheet name="(?:{re.escape(sheet_name)}|{re.escape(MONITOR_SHEET)})"[^>]*r:id="(\w+)"', wbxml)[1]
        part = "xl/" + re.search(rf'Id="{rid}"[^>]*Target="([^"]+)"', rels)[1].lstrip("/").removeprefix("xl/")
        xml = z.read(part).decode()

        for e in todo:
            ref = e["Cel"]
            r, c = int(re.search(r"\d+", ref)[0]), column_index_from_string(re.match(r"[A-Z]+", ref)[0])
            is_date = isinstance(e["Na"], dt.datetime)
            fmt = ws.cell(r, c).number_format.lower()
            style = style_of(xml, ref)
            if style is None or (is_date and not ("m" in fmt and "y" in fmt)):
                style = borrowed_style(xml, ws, ref, is_date) or style
            xml = set_cell(xml, ref, style, e["Na"])

        calc = re.search(r"<calcPr\b[^>]*/>", wbxml)
        if calc and "fullCalcOnLoad" not in calc[0]:
            wbxml = wbxml.replace(calc[0], calc[0][:-2] + ' fullCalcOnLoad="1"/>')

        args.out.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(args.out, "w") as out:
            for info in z.infolist():
                data = z.read(info.filename)
                if info.filename == part:
                    data = xml.encode()
                elif info.filename == "xl/workbook.xml":
                    data = wbxml.encode()
                out.writestr(info, data, compress_type=info.compress_type)

    # Verify: re-read the written file and compare every target cell.
    check = openpyxl.load_workbook(args.out)[MONITOR_SHEET]
    bad = [e for e in todo if not same(check[e["Cel"]].value, e["Na"])]
    for e in bad:
        print(f"!! verify failed {e['Cel']}: {check[e['Cel']].value!r} != {e['Na']!r}")
    if bad:
        raise SystemExit("Verification failed; do not use the output file.")

    lw = openpyxl.Workbook()
    ls = lw.active
    ls.title = "Toegepast"
    heads = ["Gemeente", "Nr", "Projectnaam", "Veld", "Cel", "Voor", "Na", "Besluit", "Resultaat"]
    ls.append(["Gemeente", "Nr.", "Projectnaam", "Veld", "Cel", "Monitor voor", "Geschreven", "Besluit", "Resultaat"])
    for e in plan:
        ls.append([e[h] for h in heads])
    ls.freeze_panes = "A2"
    lw.save(log_path)
    print(f"Written {args.out} ({len(todo)} cells, verified) and log {log_path}")


if __name__ == "__main__":
    main()
