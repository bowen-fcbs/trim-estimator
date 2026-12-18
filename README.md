# TrimWorks Estimator

A free estimating platform for **interior trim, millwork, and doors** contractors.

## What it does
- Create unlimited estimates for clients
- **Doors** — pick door types (hollow/solid core, prehung, barn, pocket, bifold…), sizes, hardware, and labor hours
- **Trim & molding** — priced by linear foot with automatic waste factor
- **Custom millwork** — built-ins, shelving, wainscoting, stair parts
- Automatic totals: materials, labor, markup/overhead & profit, and sales tax
- **Price catalog** — set your own default supplier prices and labor rates
- **Print / Save as PDF** — clean, client-ready estimate with your company info and a signature line
- Track estimate status: Draft, Sent, Won, Lost
- Backup & restore all your data with one click

## How to use it
Just open the website — no installation, no account, no coding. Your data is saved
automatically in your browser. Use **Backup Data** regularly to keep a safe copy.

1. Go to **My Company** and enter your business info (shows on printed estimates)
2. Go to **Price Catalog** and adjust prices to match your suppliers
3. Click **+ New Estimate** and start adding doors, trim, and millwork
4. Click **Print / Save as PDF** to give the estimate to your client

## Commercial quote template
`templates/Four_Corners_Commercial_Quote_Template.xlsx` is an Excel template for larger
commercial and multifamily bids (Div 6 / 8 / 10), based on the CSI-section proposal format GCs
already know from Carter Lumber bids. See the **Instructions** tab inside the workbook.
To rebuild it after editing the defaults, run `python3 templates/build_quote_template.py`
(needs `openpyxl`).

### Loading a takeoff into the quote
`templates/takeoff_to_quote.py` reads a takeoff and writes a filled copy of the quote template:

```
python3 templates/takeoff_to_quote.py "Oak Hall Takeoff.xlsx" --gc "Acme Builders" --set tax=0.09
```

It writes three files next to the takeoff (or to `--out-dir`):

| File | What it is |
|---|---|
| `<Job> - Quote.xlsx` | The quote template with Line Detail and Job Info filled in |
| `<Job> - lines.csv` | The normalized lines. Edit it, then rebuild with `--lines` |
| `<Job> - import report.md` | What was read and skipped, plus every line that needs a human |

**What it reads** (.xlsx, .xlsm, .xls, .csv):
- **Heelcut exports**: the FRAMING / EXTERIOR / INTERIOR / EWP sheets. The "Estimator Review" sheet is skipped but mined for job info. Remarks like `BASE - 1F  (CONFIRM ...)` go to the Internal Note, not the customer description.
- **Door and window schedules** with one row per opening (Door # / Type / Width / Height / ...). Openings with the same size and specs become one line, with the opening numbers in the Customer Note. A HW Set column becomes one "Hardware Set X" line per set, with a blank Bid Group so someone has to decide Base or Excluded.
- **Item lists** with headers like Description / SKU / Qty / UOM / Area / CSI / Notes, in any order. This covers PlanSwift and On-Screen Takeoff exports and most hand-built lists.
- **Exports with no header row** (PlanSwift folder exports, quick hand lists) as text ... qty ... UOM.

Summary, RFI, pricing, and drawing sheets are skipped. Name them with `--sheets` to read them anyway.
For a PDF takeoff, build the lines CSV by hand using the columns below, then run `--lines`.

**Useful options**
- `--sheets INTERIOR EXTERIOR` reads only those sheets. Use it when the report warns about a possible double count, meaning two sheets list the same items.
- `--area "Building 1"` sets the area for lines with none. `--area-from sheet` uses each sheet name as the area.
- `--price-book prices.csv` fills costs from a file with SKU and/or Description, Cost, and optional Labor Cost / UOM columns.
- `--set KEY=VALUE` sets any Job Info field, e.g. `prop_no=FC-2612-004`, `plans=2026-11-25`, `a1="Building A"`. `--job-json` takes the same keys from a file.
- `--alt 1="Keypad deadbolts in lieu of keyed"` sets the alternate descriptions.

**Lines CSV columns:** Bid Group, CSI Section, Area, Mark, Description, Qty, UOM, Mat Unit Cost,
Labor Unit Cost, Mat Margin, Labor Margin, Customer Note, Internal Note, Flags, Source.
Leave a margin blank to use the Job Info default.

The importer only fills in quantities and sections. Costs stay blank until an estimator prices
them, and nothing goes to a customer until someone has worked through the import report and
checked the JOB MARGIN CHECK on Job Info.

Tests: `python3 -m unittest templates/test_takeoff_to_quote.py`. The tests use made-up data only.
Don't commit customer takeoffs to this repo.
