# RES Database quarterly workflow: context for Claude Code

Handoff from a design conversation (Dec 2026). Purpose: give you enough background to extend the `res-db-update` skill and its Python scripts into a fuller pre-forecast workflow. Nothing below has been implemented yet. Treat the workbook findings as observations to re-verify, not as ground truth.

## 1. Goal

Run the whole pre-forecast RES Database update as a set of skills:

1. Update the public data (existing `res-db-update` skill).
2. QA total plant capacities and total plant generation against the previous quarter.
3. Produce charts so the user can check the changes before accepting them.
4. Use the QA to decide how to change `OUTPUT-future_CfD` and `OUTPUT-Exo_Nosub` (via their INPUT tabs).

Aurora has predefined capacities and generation by technology, split by zone and region. If public CfD data changes, the future CfD data must be adjusted to keep the same technology split in each zone and region.

Target interaction: the user says "Reduce solar capacity by 500 MW by 2050, phasing in from 2040, keep the existing split across zones and regions." A skill updates the database and shows the changes.

## 2. Agreed build order and why

| # | Skill | Why this slot |
|---|---|---|
| 1 | `res-db-snapshot` (a pre-step added to `res-db-update`) | Everything downstream compares against "previous quarter". The baseline is stale and sits in a fragile layout. |
| 2 | `res-db-qa` | The accept/reject checkpoint for the public data update. Also proves the snapshot works. Useful on its own every quarter. |
| 3 | `res-db-rebalance` | Riskiest and most valuable. Only makes sense once QA reliably says what moved. |
| 4 | Orchestrator | Last. It only sequences the others and adds pause points. |

Suggested first work: snapshot and QA together, because QA is what proves the snapshot is right.

## 3. Workflow stages

**Stage 1: snapshot and update (script, Windows + Excel COM)**
- Before any paste, copy the current capacity and generation blocks into the "Previous scenario" block of `TOTAL-PLANT CAPACITIES` and `TOTAL-PLANT GENERATION`, with a date and cycle label.
- Also save the snapshot to a sidecar file keyed by plant name (see section 5).
- Then run the existing RO/FiT/CfD download, paste and drag-formula steps, and a full recalculation.

**Stage 2: QA (res-db-qa)**
- Check the integrity cells (`OUTPUT-CfD!C2`, `TOTAL-PLANT CAPACITIES!C3`) and that the delta blocks have no errors.
- Delta tables by technology and by technology/zone/region, for capacity and generation, plus a short summary of the biggest movers.
- Charts: current vs previous, and delta. Preferred: an HTML dashboard fed by exported data (no workbook bloat, inspectable). Workbook QA-sheet charts are the alternative.
- Stop for the user's accept or reject. No other changes.

**Stage 3: decide the response (human step)**
The user compares the QA with Aurora's targets and states the change in plain English.

**Stage 4: rebalance (res-db-rebalance)**
- Parse the instruction: technology, MW change, start and end year, phasing shape, scope (future CfD, Exo_Nosub or both).
- Compute the split from each zone/region's share of the technology's cumulative capacity in the target year.
- Scale existing rows in `INPUT-future_CfD` or `INPUT-Exo_Nosub` so the technology total moves by the requested amount and shares stay the same.
- Dry run first: before/after tables and charts, totals and share checks. Ask for confirmation before writing and again after.
- Keep a record of the change so it can be reversed.
- Re-run QA to show the final position against the previous quarter.

**Orchestrator**
Calls the stages in order, pausing after QA and before any rebalance write.

## 4. Workbook map (RES Database Central-8z-Q4_2026 - updated.xlsb)

Sheets of interest: `INPUT-RO`, `OUTPUT-RO`, `INPUT-FiT`, `OUTPUT-FiT`, `INPUT-CfD`, `OUTPUT-CfD`, `INPUT-future_CfD`, `OUTPUT-future_CfD`, `INPUT-Exo_Nosub`, `OUTPUT-Exo_Nosub`, `TOTAL-PLANT CAPACITIES`, `TOTAL-PLANT GENERATION`, plus `Lookup` and `Plant lookup`.

- `INPUT-RO`, `INPUT-FiT`, `INPUT-CfD` feed their OUTPUT tabs. `OUTPUT-CfD` uses SUMPRODUCT over `INPUT-CfD` by technology, Pre/Post R4, region and zone. `INPUT-CfD` uses `Lookup` and `Plant lookup` to standardise labels.
- Plant names in `OUTPUT-CfD` column D are typed, not formulas, and nothing checks they agree with the labels in E:H.
- `TOTAL-PLANT CAPACITIES` pulls cell by cell from all five OUTPUT tabs (RO, FiT, CfD, future_CfD, Exo_Nosub). Most charts read rows of that tab.

### TOTAL-PLANT CAPACITIES layout
- Current block: rows 11-315 (formulas).
- Previous scenario block: pure pasted values, labelled e.g. "Updated: 18/02/2026 (to Q1 2026 final)".
- Delta block: formulas like `=IF(S11-S323<>"",S11-S323,"")`. The delta charts read from it.

Known problems (from the user's earlier review):
- Delta formulas are broken in at least `T793:X793` (`#REF!`).
- Row offset between current and previous is 312 for most formulas but 313 for some.
- Five rows have names that differ between the current and previous blocks (rows 114, 116, 195, 235, 236).

### TOTAL-PLANT GENERATION layout (inspected this session)
- Same three-block structure. Header row 9 ("Totals match?", "Plant in final output?", "Plant", "Plant Mask", "Unit"). Current block starts row 11. "Previous scenario" at row 318 (labelled "Updated: 18/02/2026 (to Q1 2026 final)"). "Delta to previous" at row 633.
- Cached values in the delta block showed no error values, and I found no `#REF!` formulas in the column I sampled. So the `#REF!` problem looks limited to capacities, but this was a cached-values check only, not a full audit.
- Observation: both previous blocks appear still stamped Q1 2026. If true, deltas compare against a baseline about three quarters old. Verify.

## 5. Design decisions made

- **Where it runs:** mixed. Scripts (Python + Excel COM) for the data update; Excel-side or script-driven steps for QA, charts and rebalance. The `.xlsb` cannot be written by Python libraries, so any write goes through COM, as in `local_excel_update.py`.
- **Do QA outside the fragile delta block.** The snapshot should also save the current block to a sidecar file keyed by plant name. QA joins on name with a small rename map (the five mismatches), instead of depending on row offsets. Repair the in-workbook delta block separately (lookup by plant name rather than fixed offset).
- **QA output:** prefer an HTML dashboard over workbook charts.
- **Split basis:** cumulative capacity in the target year.
- **Reduction method:** scale existing project rows (not negative adjustment rows).
- **Rebalance flow:** dry run, approve, apply via COM, recalc, verify. Log a changeset (cell, old formula, new formula) in a `REBALANCE_LOG` sheet; the changeset is also the undo mechanism. Store the baseline split used before editing.

## 6. Findings about the lever tabs (verify before relying on them)

Method: values read with `pyxlsb`, formula text with `pyxlsb2`. The workbook was not recalculated and no changes were tested. LibreOffice failed to convert the `.xlsb` in the sandbox.

### INPUT-future_CfD
- Header at row 6. Columns: B Scenario, C Technology, D RES Region, E Zone, F Entry year, G Capacity addition (MW), H Comments, then plant specs (I:N) and a yearly grid to the right.
- 379 project rows, rows 7-386, all scenario `CENTRAL`.
- Additions by technology (MW): Offshore Wind about 33,358; Floating Offshore Wind about 7,778; Onshore Wind about 2,050; Solar PV about 6,203.
- **Capacity formulas are typed arithmetic, not links.** 45 of 380 capacity cells are formulas such as `=456+24`, `=325-150`, `=273*0`. Only one references another cell (`=1200-G9`, row 10). About 20 are `*0` (zeroed projects). A rebalance should skip zero rows; for formula rows, rewrite `=expr` as `=(expr)*k` and log the original text.
- Columns I:M are lookups on technology, region and entry year (project life, degradation, exo repowering year, assumed load factor, scheme end), independent of capacity. Scaling MW should not break them. Changing the entry year would change the load factor, so phasing should change capacity, not entry year.
- Solar rows: 110 rows, rows 53-292, entry years 2030-2047. Comment groups: "AR8+" 24 rows (2,551 MW); "Further additions to smooth timeline" 70 rows (2,800 MW, mostly 200 MW per year); untagged 11 rows (852 MW).
- Solar additions from 2040 to 2047 total 1,600 MW (200 MW per year). Solar rows stop in 2047, so a "by 2050" target is capped by the data.
- Solar cumulative split by region/zone (MW): Mid z5 3,126; South z5 1,050; South z6 372; South z7 573; Rest z3 982; Rest z4 100.
- Cell `E5` is a check: warns if a plant has a missing entry year (load factor then set to 0). Row 1 holds cached values in the yearly grid area (purpose not investigated).

### INPUT-Exo_Nosub (different layout from future_CfD)
- Columns: B Scenario, C Technology, D RES Region, E Zone, F Type of capacity (Merchant, PPA, Unaccredited), G Entry year, H Switch, I Capacity addition, J Comments/source, then plant specs from L.
- Rows 7-428. Entry years run 2013-2064, so history and forecast are mixed. A rebalance must only touch entry years from the forecast start (2026) onward.
- Roughly 92 rows (Tracking Solar PV, some Solar PV and Onshore Wind) have a blank scenario; the rest say `ALL`. Check whether the output tab picks the blank-scenario rows up.
- "Solar" is ambiguous: Solar PV and Tracking Solar PV are separate technology labels (about 5.5 GW and about 2.6 GW respectively by my rough sums, including blank-scenario rows).
- Only about 11 capacity cells are formulas (e.g. `=24+300`, `=824-37`, `=233/2`).
- There is a Switch column, a coarser lever than scaling.

## 7. Phasing and split: current thinking

- Apply the ramp to capacity added per entry year, not to cumulative capacity. Example for "500 MW solar, phased in from 2040" within the data's 2040-2047 window: linear weights 1..8 (sum 36) give about 13.9 MW removed in 2040 rising to about 111 MW in 2047, totalling 500 MW and fitting within the 200 MW added per year.
- A uniform factor per entry year preserves the zone/region split within each year, but only approximately preserves the split of cumulative capacity in the target year (the mix of 2040-47 additions differs from the cumulative mix). To hold the cumulative split exactly: allocate the total change across zone/region pairs by their cumulative share, ramp each pair across years, and check no pair is asked to cut more than it has.
- Rows live in `INPUT` tabs, so cumulative capacity in the target year must account for project life (a project may have expired by the target year).

## 8. Open decisions (not yet settled)

1. Rebalance scope: future CfD only, Exo_Nosub only, or both.
2. Share basis: shares taken from only the rows being scaled (my recommendation: it is the only thing the rebalance changes) or from total technology capacity in `TOTAL-PLANT CAPACITIES`.
3. Phasing: per-entry-year (recommended) vs cumulative.
4. Whether "solar" includes Tracking Solar PV in Exo_Nosub.
5. QA output: HTML dashboard (recommended), workbook charts, or both.
6. Which entry years count as "forecast" in Exo_Nosub, and how to treat blank-scenario rows.

## 9. Existing skill and scripts (res-db-update) to build on

- `SKILL.md`, `references/column_mappings.md`, `references/download_instructions.md`.
- `scripts/process_ro.py`, `scripts/process_fit.py`, `scripts/local_excel_update.py` (writes via Excel COM / pywin32; supports `--skip-*` flags to rerun single stages).
- Directory convention: `C:\prmf-process\res-db-update\` with `files_to_update\` (read-only inputs), `updated_files\` (deliverables) and `working\` (scratch). Never write into `files_to_update\`.
- The snapshot step should slot in before the existing paste step, and should not change the existing three-folder convention.

## 10. Suggested first tasks for Claude Code

1. Read the existing skill and scripts; list where a snapshot step would plug into `local_excel_update.py`.
2. Prototype the snapshot: copy current to previous blocks on both TOTAL-PLANT tabs, stamp the label, write the sidecar file keyed by plant name.
3. Prototype QA: read current and previous by plant name, produce delta tables, the integrity checks and an HTML dashboard.
4. Only then design the rebalance dry-run planner against `INPUT-future_CfD` (the simpler lever tab).

Be careful: re-verify cell anchors and block offsets against the live workbook before writing anything, and keep the previous cycle's files untouched.
