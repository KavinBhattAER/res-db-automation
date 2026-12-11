# Snapshot layout: `TOTAL-PLANT CAPACITIES` and `TOTAL-PLANT GENERATION`

Reference for `scripts/snapshot_totals.py`. Verified against
`RES Database Central-8z-Q4_2026.xlsb` (cached values read with `pyxlsb`). Re-verify
if either tab is restructured; the script checks the anchors below at run time and
aborts without writing if they have moved.

## Three blocks per tab

| Block | Rows | Contents |
|---|---|---|
| 1. Current | 11-315 (316 = expired-subsidies line) | Formulas pulling from the OUTPUT-RO/FiT/CfD/future_CfD/Exo_Nosub tabs. Row 315 = `TOTAL won`. |
| 2. Previous scenario | 323-627 (628 = expired-subsidies line) | **Typed/pasted values only.** Label in `E318`. |
| 3. Delta to previous | capacities from row 635, generation from row 637 | Formulas comparing block 1 to block 2 **by row position**. Not touched by the snapshot. |

Block 2 sits exactly 312 rows below block 1 (`PREV_FIRST - CUR_FIRST`).

Columns (both tabs): `D` plant, `E` plant mask, `F` unit, `G` flag (`0` / `<30` / blank),
`H:BM` data by year (2013-2064; years in `H5:BM5`, dates in row 4).
Generation's previous block also has the plant name in `B`, with an
`=IF(B=D,0,1)` check in `A`.

## What the snapshot copies (values only)

| From (current) | To (previous) | Notes |
|---|---|---|
| `D11:D315` | `D323:D627` (and `B323:B627` on generation) | Names are copied so both blocks are row-aligned by construction. |
| `F11:BM315` | `F323:BM627` | Unit, flag, data. |
| `H316:BM316` | `H628:BM628` | Expired-subsidies values; its label in `D628` is left alone. |
| - | `E318` | Label: `Updated: dd/mm/yyyy (to Qn yyyy final)`. Tag comes from the `.xlsb` filename unless `--snapshot-label` is given. |

Deliberately **not** copied: `E` (plant mask, blank in block 2), `B:C` on capacities and
`C` on both (a typed plant-sheet index, "Check plant in final output"), and the delta block.

## Anchors checked before any write

`D9='Plant'`, `H5` and `BM5` numeric years, `D315='TOTAL won'`, `D627='TOTAL won'`,
`C318` contains "Previous scenario". Also: no Excel error values anywhere in the current
block (an error-ridden baseline is refused), and the workbook is recalculated first so
cached values are current.

## Sidecar files

Written to `working\snapshots\` (override with `--snapshot-dir`), named after the source workbook:

- `<stem>__snapshot_capacity.csv`, `<stem>__snapshot_generation.csv` - wide, one row per plant:
  `sheet_row, plant, plant_mask, unit, flag, 2013 ... 2064`. Join on `plant` rather than row offsets.
- `<stem>__snapshot_meta.json` - label, source, integrity-cell text (`C3`), duplicate plant
  names, and delta-block name misalignments found at the time.

## Known issues the snapshot reports but does not fix

- **Capacities delta block names disagree with the current block on 209 rows** (first at row 107:
  current has `sol_sgltrack_nosub_mid_z4`, delta has `TOTAL_tracking_sol`). The delta block's name column is typed and has drifted;
  whether its *formulas* still point at the right rows has not been audited (the `.xlsb`
  shared formulas can't be read without Excel).
- Generation: 3 rows (116, 195, 236) disagree, matching the known name mismatches.
- Capacities `T793:X793` are reported as `#REF!` in the delta block (from the earlier review).
- The delta formulas use offset 312 for most rows and 313 for some, per the earlier review.

Fixing the delta block (lookup by plant name instead of fixed offsets) is a separate piece of work.
