# res-uitvraag

Tooling for the half-yearly data request ("uitvraag") to the municipalities of RES West-Overijssel: generating the request files from the RES monitor, and bringing the returned answers back into the monitor in a reviewed, traceable way.

## Quick start

```bash
pip install -r requirements.txt

# 1. generate: one municipality, or all of them
python3 generate.py --monitor "<monitor>.xlsx" --round "<round>" --gemeente Hardenberg
python3 generate.py --monitor "<monitor>.xlsx" --round "<round>" --all
```

```bash
# 2. collect: diff returned files (in input/) against what was sent, merge into the change list
python3 collect.py --monitor "<monitor>.xlsx" --returned input/ --out "input/Wijzigingen <round>.xlsx"

# 4. apply: write approved lines into a copy of the monitor (try --dry-run first)
python3 apply.py --monitor "<monitor>.xlsx" --changes "input/Wijzigingen <round>.xlsx" \
    --out "<monitor>_YYYYMMDD.xlsx" --dry-run
```

Files are written to `output/Projectoverzicht <round> - <gemeente>.xlsx`, where `<round>` is e.g. `voorjaar 2027` (see `generate.py --help` for the default). Existing files are overwritten without asking. openpyxl prints warnings about "Data Validation extension" / "Slicer List" while reading the monitor; they are harmless, the monitor is never saved.

| File | Contents |
| ---- | -------- |
| `generate.py` | Reads the monitor, selects a municipality's active projects, writes the workbook |
| `collect.py` | Rebuilds what was sent from the monitor, diffs every returned file cell by cell (including red marking: red text or red fill, any shade), and merges the result into the change list — existing lines keep their Besluit; corrected re-sends update the line and flag it in Twijfel |
| `apply.py` | Writes approved lines into a copy of the monitor by editing only the data sheet's XML inside the .xlsx; checks each cell still holds the sent value, never overwrites a formula, sets recalc-on-open, writes a log. Understood Besluit forms are listed in its docstring (empty = accept). Derived columns (Slaagkans, Prognose, Energie, CO2, Elektriciteit) are never written, even where a value was typed over the formula |
| `sde_vermogen.py` | Adds vermogen and productie to an RVO SDE list that no longer has them (see *SDE: vermogen and productie*) |
| `layout.py` | The output layout: columns (header, monitor source, width, format, units, hidden), group headers, styles — edit this to change the file |

## Why

Each round (voorjaar / najaar) every municipality receives a *Projectoverzicht* — an Excel overview of its large-scale solar and wind projects — to check and update. Before this tooling, that file was produced by hand from the monitor (sheet `Data Veld+Wind`), and returned changes were copied back by hand. Both steps are slow and error-prone: a hand-made template quickly lags the monitor on names and corrected coordinates.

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
- **The layout is defined in code, not in a seed file.** `COLUMNS` / `GROUPS` in `layout.py` define every column (header, monitor source, width, number format, units, hidden). They were taken once from the last hand-made template (najaar 2026), which is no longer used. Deviations from it: `RES regio` removed; `Fase_ID` / `Fase` removed (they only repeated `STATUS RES`, and a single status field keeps the returned values unambiguous); `Vollasturen` added after `Vermogen`; `Gemeente` and the coordinates hidden; `Kolom1` replaced by the monitor's `Netcongestie`; the empty placeholders `Kolom2`–`Kolom5` (the monitor's unused `Dummy_2`–`Dummy_5`) removed; dates pinned to Dutch month names (`[$-413]mmm-yy`); `Verwachte realisatie` formatted as a year; empty monitor cells stay empty instead of `0`; only `Nr.` and `Projectnaam` frozen; sheet named `Data Veld+Wind` (without the monitor's quarter suffix such as `(Q2'26)`).
- **Derived from the monitor, with these transformations** (matching the existing template):
  - stopped projects (`0 Project gestopt`) are skipped entirely;
  - the column set is that of `COLUMNS` in `layout.py` — municipalities see all of those columns, including derived values; other monitor columns are not exported;
  - formulas are flattened to values;
  - the monitor's column A (internal notes such as "geen reactie") is **never** exported;
  - empty cells stay empty instead of the monitor's `0` placeholder.

## Running a round

- **Keep the generated `output/` files** until the round is closed: they are the record of what was sent. `collect.py` rebuilds what was sent from the monitor, which is only correct while the monitor is unchanged since sending.
- **Late returns:** drop them in `input/`, run `collect.py` against the monitor the files were *generated from*, review, and run `apply.py` onto the *latest* monitor. Its check that each cell still holds the sent value stops on cells changed since.
- **After applying:** open the new copy in Excel, save it once (so recalculated values are cached for `generate.py`), and run Data → Refresh All for the pivots. The dated copy is the current monitor from then on.
- **Derived columns stay formulas.** Slaagkans is derived from STATUS RES; if a value was typed over a formula, restore the formula by hand rather than writing a value.
- Keep notes on a round's state (who returned, decisions, open items) in `input/`, not in this README.

## SDE: vermogen and productie

RVO's lists of SDE projects (*projecten in beheer*) up to January 2026 give vermogen (MW) and beschikte productie (MWh/year) per project; later lists only give the maximum subsidy. `sde_vermogen.py` fills them in again.

### How to use

1. Download the latest list from RVO (*SDE projecten in beheer*, .xlsx). Keep the January 2026 list too: it is the last one with vermogen and productie, and the script needs it every time.
2. Run:

   ```bash
   python3 sde_vermogen.py --list "<SDE-projecten-in-beheer-okt-2026>.xlsx" \
       --jan "<SDE-projecten-in-beheer-januari-2026>.xlsx" \
       --out "<SDE okt 2026 - dak WO met vermogen>.xlsx"
   ```

   Both lists are only read, never changed. The result is a new workbook with only the projects that match `--regio` and `--opstelling` (default `"Regio West-Overijssel"` and `Daksysteem`; give the values exactly as in the list's *RES-regio* and *Opstelling zon-pv* columns), with all of the list's columns plus five new ones: *Vermogen (MW)*, *Beschikte productie per jaar (MWh)*, *Vermogen min (MW)*, *Vermogen max (MW)* and *Methode*. The script prints how many projects got each method.
3. Read *Methode* per project:
   - `jan 2026 (exact)` — copied from the January list, matched on *Referentie*. Rounds up to SDE++ 2024.
   - `geschat, fase 1` / `geschat, max bedrag (...)` — estimated from the maximum subsidy (see below); *Vermogen min* and *max* give the range the true value lies in. Mark these as estimates wherever they are used.
   - `onbekend` — neither: a project missing from the January list, or a round or category not in the script's table.
4. **A new SDE round** (e.g. SDE++ 2026) comes out as `onbekend` until its amounts are added to `AMOUNTS` in `sde_vermogen.py`: one row per category, keyed on the *Thema* exactly as it appears in the list, with the phase 1 and maximum basisbedrag (art. 87 of that round's Aanwijzingsregeling) and the basiselektriciteitsprijs and vollasturen (art. 89). The Aanwijzingsregeling is in the Staatscourant; the .html version on zoek.officielebekendmakingen.nl has the tables.

### Method

- **Rounds up to SDE++ 2024** are copied, not calculated. The maximum subsidy changes over time (a few percent lower for most built projects), so recalculating them from a later list would drift.
- **SDE++ 2025** is estimated from the maximum subsidy:
  - productie (MWh/year) = maximale subsidie ÷ (looptijd × (basisbedrag − basiselektriciteitsprijs) × 1000)
  - vermogen (MW) = productie ÷ vollasturen
  - Rooftop amounts (Stcrt. 2025, 23407): basiselektriciteitsprijs 0.0393 €/kWh, vollasturen 840, looptijd 15 years; basisbedrag in phase 1 0.0764 (< 1 MWp) / 0.0747 (≥ 1 MWp), maximum 0.0843 / 0.0769 (0.0880 / 0.0806 with dakaanpassing). The list does not say in which phase a project applied; the script uses the phase 1 amount, and the maximum where phase 1 would put a project outside its size category.
- **Why this works:** the maximum subsidy is productie × looptijd × (basisbedrag − basiselektriciteitsprijs), and vollasturen are fixed per round and category. Applicants may request a lower basisbedrag than the maximum, which is the only source of error.
- **Checks:** with the 2024 amounts (Stcrt. 2024, 21599) the formula reproduces the January 2026 vermogen of SDE++ 2024 rooftop projects within 1% for 84% and within 5% for 95% of them. For SDE++ 2025, the phase 1 amount puts 10 of the 35 small rooftop projects in the Netherlands at exactly 0.999 MW (the usual size just under the 1 MWp limit); the maximum amount would put them at 0.824 MW, so most applied in phase 1.

## Data and privacy

The monitor and all generated / returned files contain project data and stay **outside git**: `input/`, `output/` and `returned/` are git-ignored, as are all `*.xlsx` / `*.csv` files anywhere in the tree. Never commit them, and check `git status` before every commit.

## Related

- [`npres-pipeline`](../npres-pipeline) — syncs the same monitor into the NP RES GeoPackage; its README documents the monitor's column semantics and known data quirks.
