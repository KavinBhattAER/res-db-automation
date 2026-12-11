# Delta block: audit and one-time fix

`scripts/audit_delta_block.py` (read-only) and `scripts/fix_delta_block.py` (dry run by default)
exist because the "Delta to previous" blocks on `TOTAL-PLANT CAPACITIES` / `TOTAL-PLANT GENERATION`
had drifted. Both need Excel + pywin32. This is a **one-time migration of the workbook**, not a
per-cycle step: the fixed formulas live in the workbook, and each cycle's output becomes the next
cycle's input.

## What the audit found (Q4 2026 workbook, after a snapshot)

Capacities (delta rows 635-933): 2013-2023 (`H:R`) hard-coded on 284 rows; `wof_cfd_future` rows
783-792 compare against the previous block one row too low; `#REF!` at row 793 (`T:BM`) and errors
on rows 794, 851, 930, 932; stale labels on rows 731, 813, 852; 11 current plants have no delta row
(six tracking-solar rows, `sol_btm`, `wof_nosub_escot_z3`, `fow_cfd_future_escot_z8`,
`fow_nosub_escot_z8`, `Total wof deployed by year`). Generation (rows 637-941): 302 of 305 rows
are formulas and 299 match; three label problems only.

## What the fix does

Every audited row gets one name-based formula across `H:BM`:
`=N(INDEX(col$11:col$316, MATCH($D<row>, $D$11:$D$316, 0))) - N(INDEX(col$323:col$628, MATCH($D<row>, $D$323:$D$628, 0)))`.
A label that is not found gives `#N/A` (visible) instead of silently comparing two different plants.
Rows are never inserted, moved or deleted, so charts that read fixed delta rows keep working.
Stale labels are corrected only where the row's own formula already points at one plant with the same
name in both blocks. Rows with a blank, duplicate or wildcard label are left alone and listed.

`--apply` also recalculates, re-audits, and runs a live test (changes one previous-block cell,
checks the delta moves by that amount, restores it) before saving `<name> - delta fixed.xlsb`.
The input is never modified; a cell-by-cell change log (old -> new) is written to the report dir.

## Keeping it fixed

The drift came from plants being added to the current block without a matching delta row. The fix
does not add rows. After each update, re-run the audit (or the QA skill's equivalent check) and look
at "Current-block plants with no row in the delta block".
