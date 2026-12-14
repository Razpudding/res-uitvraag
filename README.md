# res-uitvraag

Tooling for the half-yearly data request ("uitvraag") to the municipalities of RES West-Overijssel: generating the request files from the RES monitor, and bringing the returned answers back into the monitor in a reviewed, traceable way.

**Status (2026-12-10):** all four steps are built. Najaar 2026: 7 of 11 municipalities returned their file, the change list was reviewed, and the approved changes were written to a *copy* of the monitor (see *Status and next steps*).

## Quick start

```bash
pip install -r requirements.txt

# one municipality
python3 generate.py --monitor "../../RES Monitor WO/RES West monitor_data_26_Q4.xlsx" --gemeente Hardenberg

# all municipalities
python3 generate.py --monitor "../../RES Monitor WO/RES West monitor_data_26_Q4.xlsx" --all
```

```bash
# 2. collect: diff returned files (in input/) against what was sent, merge into the change list
python3 collect.py --monitor "<monitor>.xlsx" --returned input/ --out "input/Wijzigingen najaar 2026.xlsx"

# 4. apply: write approved lines into a copy of the monitor (try --dry-run first)
python3 apply.py --monitor "<monitor>.xlsx" --changes "input/Wijzigingen najaar 2026.xlsx" \
    --out "<monitor>_YYYYMMDD.xlsx" --dry-run
```

Files are written to `output/Projectoverzicht najaar 2026 - <gemeente>.xlsx` (change the round with `--round "voorjaar 2027"`). Existing files are overwritten without asking. openpyxl prints warnings about "Data Validation extension" / "Slicer List" while reading the monitor; they are harmless, the monitor is never saved.

| File | Contents |
| ---- | -------- |
| `generate.py` | Reads the monitor, selects a municipality's active projects, writes the workbook |
| `collect.py` | Rebuilds what was sent from the monitor, diffs every returned file cell by cell (including red marking: red text or red fill, any shade), and merges the result into the change list — existing lines keep their Besluit; corrected re-sends update the line and flag it in Twijfel |
| `apply.py` | Writes approved lines into a copy of the monitor by editing only the data sheet's XML inside the .xlsx; checks each cell still holds the sent value, never overwrites a formula, sets recalc-on-open, writes a log. Understood Besluit forms are listed in its docstring (empty = accept). Derived columns (Slaagkans, Prognose, Energie, CO2, Elektriciteit) are never written, even where a value was typed over the formula |
| `layout.py` | The output layout: columns (header, monitor source, width, format, units, hidden), group headers, styles — edit this to change the file |

## Why

Each round (voorjaar / najaar) every municipality receives a *Projectoverzicht* — an Excel overview of its large-scale solar and wind projects — to check and update. Until now that file was produced by hand from the monitor (`RES West monitor_data_26_Q4.xlsx`, sheet `Data Veld+Wind`), and returned changes were copied back by hand. Both steps are slow and error-prone: the najaar 2026 template, for example, already lagged the monitor on 4 project names and 25 corrected coordinates by the time it was compared.

The template turns out to be a purely mechanical derivation of the monitor sheet, so it can be generated — and the returned files can be diffed against what was sent instead of relying on red markings.

## Workflow

```
 monitor (.xlsx) ──1. generate──▶ 11 × Projectoverzicht <gemeente>.xlsx ──▶ municipalities
                                                                                │
 monitor (.xlsx) ◀──4. apply── reviewed change list ◀──3. review── 2. collect ◀─┘
```

1. **Generate** — read the monitor and write one file per municipality, with a single sheet (`Data Veld+Wind`) holding only that municipality's active projects. The explanation (what we ask, how to mark changes, contact details) goes in the accompanying email, not in the file.
2. **Collect** — read all returned files and compare every cell with what was sent (rebuilt from the monitor the files were generated from). Output: one change list per round (`input/Wijzigingen <round>.xlsx`): a line per changed cell with sent → returned value, whether it was marked red, a *Twijfel* column with doubts, and an empty *Besluit* column for the reviewer. Anomalies (rows without Nr., missing or extra projects, extra columns) are printed.
3. **Review** — the change list is checked by a person, who fills in *Besluit* (empty = accept). Nothing reaches the monitor without that review.
4. **Apply** — approved changes are written into a new, date-stamped copy of the monitor (`<monitor>_YYYYMMDD.xlsx`); formatting is not changed, traceability comes from the `- log.xlsx` written next to it (cell, value before, value written, decision).

## Design decisions

- **One file per municipality, not one file with a selector.** A formula-based filter (`FILTER`) produces read-only output, an auto-filter driven by a dropdown needs a macro (`.xlsm`, often blocked by municipal IT), and either way every municipality would receive every other municipality's data.
- **Change detection by diff, not by red marking.** Red marking stays in the instructions as a courtesy, but the collect step compares values, so unmarked changes are still caught.
- **The monitor is only read by the generator, never saved by Python.** The monitor contains slicers, pivots and data-validation extensions that `openpyxl` drops on save. The apply step therefore edits the data sheet's XML inside the .xlsx directly and copies every other part byte for byte; Excel recalculates on open. After applying, open the copy in Excel, save it once (so recalculated values are cached for `generate.py`), and run Data → Refresh All for the pivots.
- **The layout is defined in code, not in a seed file.** `COLUMNS` / `GROUPS` in `layout.py` define every column (header, monitor source, width, number format, units, hidden). They were taken once from `Projectoverzicht template najaar 2026.xlsx`; that file is no longer used. Deviations from it: `RES regio` removed; `Fase_ID` / `Fase` removed (they only repeated `STATUS RES`, and a single status field keeps the returned values unambiguous); `Vollasturen` added after `Vermogen`; `Gemeente` and the coordinates hidden; `Kolom1` replaced by the monitor's `Netcongestie`; the empty placeholders `Kolom2`–`Kolom5` (the monitor's unused `Dummy_2`–`Dummy_5`) removed; dates pinned to Dutch month names (`[$-413]mmm-yy`); `Verwachte realisatie` formatted as a year; empty monitor cells stay empty instead of `0`.
- **Derived from the monitor, with these transformations** (matching the existing template):
  - stopped projects (`0 Project gestopt`) are skipped entirely;
  - the column set is that of `COLUMNS` in `layout.py` — municipalities see all of those columns, including derived values; other monitor columns are not exported;
  - formulas are flattened to values;
  - the monitor's column A (internal notes such as "geen reactie") is **never** exported;
  - empty cells stay empty instead of the monitor's `0` placeholder.

## Status and next steps

**Done**

- `generate.py` + `layout.py` produce the data tab. Decided: stopped projects are skipped; municipalities see all columns in `COLUMNS`; empty cells stay empty; only `STATUS RES` (no `Fase_ID` / `Fase`); `Vollasturen` included; no `Kolom2`–`Kolom5`; only `Nr.` and `Projectnaam` frozen; sheet name `Data Veld+Wind` (without the monitor's `(Q2'26)`); explanation sent by email rather than as a tab.
- `--all` generates 11 files with 76 projects in total, which equals the number of active projects in the monitor.
- Verified for Hardenberg against the najaar 2026 template: same 14 projects, and every cell identical except (a) 207 cells where the template showed `0` and the generated file is empty, (b) 14 real differences that are all newer monitor data — 12 coordinates corrected on 2026-10-20 (IDs 17, 18, 24, 94, 95, 119), ID 95's name (template still had "(2)"), and ID 20's Verwachte realisatie (the template showed 2022 as the date 1905-07-14).

- Najaar 2026 collect/review/apply: returned by Dalfsen, Deventer, Hardenberg, Kampen, Raalte, Steenwijkerland, Zwolle (not: Olst-Wijhe, Ommen, Staphorst, Zwartewaterland). 46 lines reviewed; 36 cells written, 10 skipped by decision, to `RES West monitor_data_26_Q4_20261210.xlsx` plus `RES West monitor_data_26_Q4_20261210 - log.xlsx`. The Slaagkans formula was afterwards restored by hand in T123–T125 (Hardenberg 119, Zwolle 120, Zwolle 121), where a value had been typed over it before this round. Decided: Slaagkans stays a formula (derived from STATUS RES); Zwolle 121's smaller size is entered as Oppervlak zonnepark (Vermogen/Productie follow by formula).
- "What was sent" is rebuilt from the monitor rather than from a stored snapshot. This only holds while the monitor is unchanged since sending; for the next round, keep the generated `output/` files as the snapshot.

- Impact of najaar 2026 on the production prognosis (incl. the Slaagkans fix): 757.0 → 779.0 GWh/year (+21.9, +2.90%), almost entirely Windpark A1 (Deventer 115, phase 1 → 2: +32 GWh).

**Next**

1. Refresh the pivots (Data → Refresh All) in `RES West monitor_data_26_Q4_20261210.xlsx`; it is the current monitor from now on (the undated file is the state the najaar 2026 files were generated from).
2. Province wind list (`RES Monitor WO/2026 Q4/Monitor wind - 1.2 windenergie_261208.xlsx`, sheet `Projectenlijst`) differs from the monitor; decide per project, then apply: status 2 instead of 1 for IDs 105, 117, 118, 123 and 114 (province: Windpark Ondersloot); ID 98 Windpark N50 split into Zalkerbroek N50 + Kamperveen N50 (phase 2); ID 95 named Windpark Bergentheimerveen; ID 110 Dalfserveld-west 18 MW / 60 GWh instead of 6 / 20; ID 33 still in production at the province. Together +152.5 GWh prognosis if the province is followed.
3. Late returns (Olst-Wijhe, Ommen, Staphorst, Zwartewaterland): drop them in `input/`, run `collect.py` against the *undated* monitor (the one the files were generated from), decide, and `apply.py` onto the latest monitor — its check that each cell still holds the sent value will stop on cells changed since.
4. Other derived columns with formula gaps, noted but not fixed: `Besparing_CO2 (kton)` and `Elektriciteit` hold a typed value or nothing instead of the formula in ~32 project rows (mostly projects added later).

## Data and privacy

The monitor and all generated / returned files contain project data and stay **outside git**: `input/`, `output/` and `returned/` are git-ignored, as are all `*.xlsx` / `*.csv` files anywhere in the tree. Never commit them, and check `git status` before every commit.

## Related

- [`npres-pipeline`](../npres-pipeline) — syncs the same monitor into the NP RES GeoPackage; its README documents the monitor's column semantics and known data quirks.
