"""Add vermogen and productie to an SDE 'projecten in beheer' list that no longer has them.

RVO's lists after January 2026 only give the maximum subsidy. This script fills in:
  1. projects up to SDE++ 2024: vermogen and productie copied from the January 2026 list
     (the last one that had them), matched on Referentie. Exact.
  2. projects whose Thema is in AMOUNTS (now: SDE++ 2025 rooftop): estimated from the maximum
     subsidy with the amounts in that round's Aanwijzingsregeling (2025: Stcrt. 2025, 23407, art. 87 and 89):
         productie (MWh/jaar) = maximale subsidie / (looptijd * (basisbedrag - basiselektriciteitsprijs) * 1000)
         vermogen (MW)        = productie / vollasturen
     The basisbedrag is the phase 1 amount (most 2025 projects applied in phase 1). Where that
     gives a size outside the category (>= 1 MWp in a '< 1 MWp' category), the maximum amount
     (phases 2-5) is used instead. Both bounds are written.
  3. anything else: left empty, marked 'onbekend'.

Usage:
    python sde/sde_vermogen.py --list sde/input/<SDE-projecten-in-beheer-okt-2026.xlsx> \
        --jan sde/input/<SDE-projecten-in-beheer-januari-2026.xlsx>
        [--regio "Regio West-Overijssel"] [--opstelling Daksysteem] [--out-dir <folder>]

The result is written to <out-dir>/<name of the --list file> met vermogen.xlsx (overwritten without asking);
<out-dir> defaults to the output/ folder next to this script.
"""

import argparse
from pathlib import Path

import openpyxl
from openpyxl.styles import Font

# Amounts per category, keyed on the Thema exactly as RVO writes it in the list. Values in euro/kWh.
# From the round's Aanwijzingsregeling: art. 87 (fasebedrag in fase 1, and the maximum over all phases)
# and art. 89 (vollasturen, basiselektriciteitsprijs). To add a round, add its rows here.
AMOUNTS = {
    # Thema: (basisbedrag fase 1, basisbedrag max, basiselektriciteitsprijs, vollasturen, category < 1 MWp)
    # SDE++ 2025: Stcrt. 2025, 23407
    "2025 Zon-PV >= 15 kWp & < 1 MWp dak": (0.0764, 0.0843, 0.0393, 840, True),
    "2025 Zon-PV >= 1 MWp dak": (0.0747, 0.0769, 0.0393, 840, False),
    "2025 Zon-PV >= 15 kWp & < 1 MWp dakaanpassing": (0.0764, 0.0880, 0.0393, 840, True),
    "2025 Zon-PV >= 1 MWp dakaanpassing": (0.0747, 0.0806, 0.0393, 840, False),
}
HEADER_ROW_JAN, HEADER_ROW_NEW = 10, 11


def load(path, header_row):
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0]
    rows = ws.iter_rows(min_row=header_row, values_only=True)
    hdr = [str(h).strip() if h else None for h in next(rows)]
    if "Referentie" not in hdr:
        raise SystemExit(f"{path}: no 'Referentie' column in row {header_row}")
    return hdr, [dict(zip(hdr, r)) for r in rows if r[hdr.index("Referentie")]]


def estimate(d):
    """Return (vermogen, productie, vermogen_min, vermogen_max, methode) for a project in AMOUNTS."""
    fase1, top, basisprijs, vlh, small = AMOUNTS[d["Thema"]]
    per_mwh = lambda b: (b - basisprijs) * 1000
    prod = lambda b: d["Maximale subsidie [€]"] / d["Looptijd [jr.]"] / per_mwh(b)
    p_f1, p_top = prod(fase1), prod(top)
    v_f1, v_top = p_f1 / vlh, p_top / vlh
    if small and v_f1 >= 1:
        return v_top, p_top, v_top, 1.0, "geschat, max bedrag (fase 1 past niet in categorie)"
    if not small and v_top < 1:
        return v_f1, p_f1, v_f1, v_f1, "geschat, fase 1 (max bedrag past niet in categorie)"
    return v_f1, p_f1, v_top, v_f1, "geschat, fase 1"


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--list", required=True, type=Path, help="newer SDE list without vermogen/productie")
    ap.add_argument("--jan", required=True, type=Path, help="SDE list of January 2026 (with vermogen)")
    ap.add_argument("--out-dir", default=Path(__file__).resolve().parent / "output", type=Path)
    ap.add_argument("--regio", default="Regio West-Overijssel")
    ap.add_argument("--opstelling", default="Daksysteem")
    args = ap.parse_args()

    _, jan_rows = load(args.jan, HEADER_ROW_JAN)
    jan = {d["Referentie"]: d for d in jan_rows}
    hdr, rows = load(args.list, HEADER_ROW_NEW)
    rows = [d for d in rows if d["RES-regio"] == args.regio and d["Opstelling zon-pv"] == args.opstelling]

    out_cols = [h for h in hdr if h]
    extra = ["Vermogen (MW)", "Beschikte productie per jaar (MWh)", "Vermogen min (MW)", "Vermogen max (MW)", "Methode"]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "SDE met vermogen"
    ws.append(out_cols + extra)
    for c in ws[1]:
        c.font = Font(bold=True)
    counts = {}
    for d in rows:
        j = jan.get(d["Referentie"])
        if j and isinstance(j.get("Vermogen"), (int, float)):
            v, p = j["Vermogen"], j["Beschikte productie per jaar"]
            vals = (v, p, v, v, "jan 2026 (exact)")
        elif d["Thema"] in AMOUNTS:
            vals = estimate(d)
        else:
            vals = (None, None, None, None, "onbekend")
        counts[vals[4]] = counts.get(vals[4], 0) + 1
        ws.append([d[h] for h in out_cols] + list(vals))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    out = args.out_dir / f"{args.list.stem} met vermogen.xlsx"
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    print(f"{len(rows)} projects ({args.regio}, {args.opstelling}) written to {out}")
    for k, n in sorted(counts.items(), key=lambda x: -x[1]):
        print(f"  {n:>5}  {k}")


if __name__ == "__main__":
    main()
