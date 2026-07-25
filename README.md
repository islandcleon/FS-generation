# Audited Financial Statements Generator

Rolls last year's audited financial statements (`.docx`) forward to the
current year using the current year's trial balance (`.xlsx`):

1. Every comparative table's **old current-year column becomes the new
   prior-year column** (a straight shift, verbatim).
2. The **new current-year column is filled** by matching each statement/note
   line to a keyword in the trial balance's "Groupings" column and pulling
   that keyword's current-year total.
3. A handful of **dates are rolled forward by one year** (cover page period
   statement, "as at"/"financial year ended" phrases, and date-based table
   headers).
4. A **review report (CSV)** lists every line that was touched, so nothing
   is silently guessed in an audit document -- subtotal rows, unmatched
   rows, and matches that couldn't be numerically confirmed are always left
   blank and flagged for manual completion.

## Requirements

```bash
python3 -m venv .venv
source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -r requirements.txt
```

## Usage

```bash
python main.py \
  --last-year-docx "FS sample FY23.docx" \
  --current-year-xlsx "FS sample (3 stt only).xlsx"
```

This produces (next to the input docx, by default):

- `FS sample FY23 FY2024.docx` -- the rolled-forward statements
- `FS sample FY23 FY2024 review.csv` -- the reconciliation/review report
- `mapping_config.json` -- the label -> keyword mapping (created/updated in
  the current directory; reuse it across years, see below)

Other options (`python main.py --help`):

| Flag | Purpose |
|---|---|
| `--output PATH` | Where to write the generated `.docx` |
| `--mapping-config PATH` | Path to the mapping config (default `./mapping_config.json`) |
| `--report PATH` | Where to write the CSV review report |
| `--tb-sheet NAME` | Trial Balance sheet name in the xlsx (default `TB`) |
| `--old-current-year YEAR` | Override the year the input docx's current-year column represents (default: xlsx period end year - 1) |

## How matching works

The xlsx's `TB` sheet is expected to have, for each account row: an account
name, a **"Groupings"** column (the keyword used to roll up accounts into
financial statement line items, e.g. `Investment in Subsidiary Companies`,
`Other Receivables`, `Share Capital`), a **"Finals"** column (current year
balance) and a **"PY"** column (prior year balance, as recomputed inside the
same working file).

For each docx statement/note row:

1. The row's label is matched against the trial balance keywords using
   normalized text similarity (`fs_generator/matching.py`).
2. The match is **cross-checked**: the docx's existing current-year value
   (about to become the new prior-year value) is compared against the
   xlsx's own prior-year total for that keyword. If they reconcile (same
   magnitude, same or flipped sign), that confirms both the match and the
   sign convention to use.
3. Only confirmed matches (or unconfirmed matches with a high text-similarity
   score) are written. Everything else -- no match, an unreconciled match, or
   a detected subtotal/total row -- is left **blank** and flagged in the
   review report rather than guessed.

### The mapping config file

`mapping_config.json` records, for every row label seen, which keyword and
sign it resolved to:

```json
{
  "entries": {
    "investment in a subsidiary": {
      "keyword": "Investment in Subsidiary Companies",
      "sign": 1,
      "confidence": 0.81,
      "source": "auto-confirmed",
      "label": "Investment in a subsidiary",
      "mode": "balance"
    }
  }
}
```

- Edit `keyword` / `sign` by hand to correct a bad guess, or fill in
  `keyword` for a row that had no match -- the next run will use your
  edit instead of re-guessing.
- `mode` can be set to `"movement"` for cash-flow lines that represent a
  **change** in a balance rather than the balance itself (e.g. "Repayment to
  holding company"); the tool computes `current year balance - prior year
  balance` for that keyword instead of using the raw current year balance.
  The tool never infers this automatically -- it's a judgment call.
- Re-run the tool year after year with the same config file and it gets
  more complete each time.

## Known limitations (by design)

This produces a strong first draft, not a final audited document --
always review the CSV report and spot-check the generated docx before
sign-off:

- **Subtotal/total rows are never computed automatically.** Nested
  subtotals (e.g. "Total assets" = a non-current asset + a current-assets
  subtotal) are too easy to get subtly wrong with a generic heuristic, so
  these are always left blank and flagged.
- **Cash-flow "movement" lines** (financing/investing activities that are a
  change in a balance, not the balance itself) often can't be confirmed by
  the balance-based reconciliation check and need either a manual figure or
  a `"mode": "movement"` mapping override.
- **Date rollforward is intentionally narrow.** It only touches the cover
  page date, phrases containing "as at"/"financial year ended"/"period
  ended", and date-based table headers -- specifically to avoid corrupting
  unrelated dates elsewhere in the document (e.g. accounting standards'
  effective dates in the adoption tables). Always skim the console output's
  list of date changes.
- Matching assumes the xlsx has a `TB` sheet with a "Groupings"-style keyword
  column, a "Finals" (current year) column, and a "PY" (prior year) column
  in the positions used by the sample file (columns `G`, `F`, `S`
  respectively). Pass different column letters via `load_trial_balance()` in
  `fs_generator/xlsx_reader.py` if your working file differs.

## Project layout

```
fs_generator/
  xlsx_reader.py     # parses the TB sheet into keyword -> CY/PY totals
  number_format.py   # parses/formats figures the way the docx displays them
  matching.py         # label normalization, fuzzy matching, sign calibration,
                       # mapping config load/save
  docx_processor.py   # comparative-table detection, column shift, value fill,
                       # subtotal handling, scoped date rollforward
  report.py           # CSV + console reconciliation report
  cli.py               # argparse entry point
main.py                # convenience wrapper around fs_generator.cli
```
