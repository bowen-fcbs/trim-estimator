---
name: takeoff-to-quote
description: Convert a takeoff (Heelcut export, PlanSwift/OST export, door or window schedule, hand-built Excel/CSV list) into the Four Corners commercial quote template. Use when someone drops a takeoff file and wants it in the FCBS quote format, or wants a takeoff re-run after edits.
---

# Takeoff to FCBS quote

The converter is `templates/takeoff_to_quote.py`. It builds on `templates/build_quote_template.py`. The README section "Loading a takeoff into the quote" lists every option.

## Workflow

1. **Get the file local.** Keep customer takeoffs out of the repo. Put them in the scratchpad, or in the folder the user chose. For SharePoint or Outlook files, download them with the Microsoft 365 connector first.
2. **Run a first pass** with no `--sheets`, and write the output somewhere the user can open:
   `python3 templates/takeoff_to_quote.py "<takeoff>.xlsx" --out-dir "<folder>" [--gc "..."] [--job-name "..."]`
3. **Read the import report** (`<Job> - import report.md`) before anything else:
   - **Possible double count:** two sheets list the same items, e.g. a cleaned-up list and the raw takeoff. Pick one and re-run with `--sheets`.
   - **Sheets:** check that every sheet with real quantities was read. Also check that summary or pricing sheets were skipped.
   - **Not imported:** rows with no quantity, rows with a quantity but no description, door-schedule trim/LF columns, and formulas with no saved values. If formulas have no saved values, ask the user to open the file in Excel, save it, and send it again.
   - **Needs attention:** lines with no CSI section, missing UOMs, notes like confirm / TBD / allowance / by others, and hardware sets with no Bid Group.
4. **Fix the lines in the CSV, not the xlsx.** Edit `<Job> - lines.csv` to fix CSI sections, set the Bid Group on hardware sets (Base, or Excluded if by others), set areas, and fill UOMs. Rebuild with `--lines "<Job> - lines.csv"`, carrying over the same `--job-name`, `--gc` and `--set` values.
5. **Hand it back** with a short summary:
   - line count by CSI section
   - what still needs a human: the flags, the missing costs, the Job Info fields to fill (tax rate for the county, proposal #, plans date, bond)

## Rules

- **Don't invent costs.** Costs come from the takeoff, a `--price-book`, or the estimator.
- **Don't guess** product specs, code requirements (wind-borne debris, DP ratings, fire ratings) or lead times. Leave the flag in place and say what needs checking.
- **Customer-facing sheets** are Proposal, Area Breakout and Bid Summary only. Line Detail and Job Info show cost and margin and never go to a customer.
- **Margin or pricing exceptions** go to Bowen. **Installed-sales scope** (trim, doors, hardware, closets) goes to Garth.
- **Run the tests** after changing either script: `python3 -m unittest templates/test_takeoff_to_quote.py`. If you add a fixture, use made-up data.
- **To check formulas** after a template change, recalc a generated quote with LibreOffice (the xlsx skill's `recalc.py`) and confirm 0 errors. LibreOffice ignores the dynamic print areas, so its PDFs show extra blank pages. Excel doesn't.
