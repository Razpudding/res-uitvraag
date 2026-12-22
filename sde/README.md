# SDE: vermogen and productie

RVO's lists of SDE projects (*projecten in beheer*) up to January 2026 give vermogen (MW) and beschikte productie (MWh/year) per project; later lists only give the maximum subsidy. `sde_vermogen.py` fills them in again. This is a separate step from the uitvraag in the main [README](../README.md); it only shares the repository.

| Folder / file | Contents |
| ---- | -------- |
| `sde_vermogen.py` | The script |
| `input/` | RVO's SDE lists: the latest one and the January 2026 one (git-ignored) |
| `output/` | Results, `<list name> met vermogen.xlsx` (git-ignored) |

## How to use

1. Download the latest list from RVO (*SDE projecten in beheer*, .xlsx) into `sde/input/`. Keep the January 2026 list there too: it is the last one with vermogen and productie, and the script needs it every time.
2. Run, from the repository root:

   ```bash
   python3 sde/sde_vermogen.py --list "sde/input/<SDE-projecten-in-beheer-okt-2026>.xlsx" \
       --jan "sde/input/SDE-projecten-in-beheer-januari-2026.xlsx"
   ```

   Both lists are only read, never changed. The result is written to `sde/output/<name of the --list file> met vermogen.xlsx` (another folder with `--out-dir`; an existing file is overwritten without asking): a new workbook with only the projects that match `--regio` and `--opstelling` (default `"Regio West-Overijssel"` and `Daksysteem`; give the values exactly as in the list's *RES-regio* and *Opstelling zon-pv* columns), with all of the list's columns plus five new ones: *Vermogen (MW)*, *Beschikte productie per jaar (MWh)*, *Vermogen min (MW)*, *Vermogen max (MW)* and *Methode*. The script prints how many projects got each method.
3. Read *Methode* per project:
   - `jan 2026 (exact)` — copied from the January list, matched on *Referentie*. Rounds up to SDE++ 2024.
   - `geschat, fase 1` / `geschat, max bedrag (...)` — estimated from the maximum subsidy (see below); *Vermogen min* and *max* give the range the true value lies in. Mark these as estimates wherever they are used.
   - `onbekend` — neither: a project missing from the January list, or a round or category not in the script's table.
4. **A new SDE round** (e.g. SDE++ 2026) comes out as `onbekend` until its amounts are added to `AMOUNTS` in `sde/sde_vermogen.py`: one row per category, keyed on the *Thema* exactly as it appears in the list, with the phase 1 and maximum basisbedrag (art. 87 of that round's Aanwijzingsregeling) and the basiselektriciteitsprijs and vollasturen (art. 89). The Aanwijzingsregeling is in the Staatscourant; the .html version on zoek.officielebekendmakingen.nl has the tables.

## Method

- **Rounds up to SDE++ 2024** are copied, not calculated. The maximum subsidy changes over time (a few percent lower for most built projects), so recalculating them from a later list would drift.
- **SDE++ 2025** is estimated from the maximum subsidy:
  - productie (MWh/year) = maximale subsidie ÷ (looptijd × (basisbedrag − basiselektriciteitsprijs) × 1000)
  - vermogen (MW) = productie ÷ vollasturen
  - Rooftop amounts (Stcrt. 2025, 23407): basiselektriciteitsprijs 0.0393 €/kWh, vollasturen 840, looptijd 15 years; basisbedrag in phase 1 0.0764 (< 1 MWp) / 0.0747 (≥ 1 MWp), maximum 0.0843 / 0.0769 (0.0880 / 0.0806 with dakaanpassing). The list does not say in which phase a project applied; the script uses the phase 1 amount, and the maximum where phase 1 would put a project outside its size category.
- **Why this works:** the maximum subsidy is productie × looptijd × (basisbedrag − basiselektriciteitsprijs), and vollasturen are fixed per round and category. Applicants may request a lower basisbedrag than the maximum, which is the only source of error.
- **Checks:** with the 2024 amounts (Stcrt. 2024, 21599) the formula reproduces the January 2026 vermogen of SDE++ 2024 rooftop projects within 1% for 84% and within 5% for 95% of them. For SDE++ 2025, the phase 1 amount puts 10 of the 35 small rooftop projects in the Netherlands at exactly 0.999 MW (the usual size just under the 1 MWp limit); the maximum amount would put them at 0.824 MW, so most applied in phase 1.

## Data

The SDE lists and the results stay **outside git**: the contents of `input/` and `output/` are git-ignored, as are all `*.xlsx` files. Check `git status` before every commit.
