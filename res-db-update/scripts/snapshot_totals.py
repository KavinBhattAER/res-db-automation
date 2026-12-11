#!/usr/bin/env python3
"""
snapshot_totals.py - copy the CURRENT capacity / generation blocks into the
"Previous scenario" blocks of the RES Database, before any new data is pasted.

Why: 'TOTAL-PLANT CAPACITIES' and 'TOTAL-PLANT GENERATION' each have three
blocks - (1) current, by plant (formulas), (2) previous scenario (pasted
values), (3) delta to previous (formulas comparing 1 against 2). The "previous"
block has to be refreshed every cycle, BEFORE the update changes block 1,
otherwise the deltas compare against an out-of-date baseline.

What it does (per tab):
  1. Checks the layout anchors (abort, no writes, if the sheet has moved).
  2. Fully recalculates, reads the current block and aborts if it contains
     Excel errors (an error-ridden baseline is worse than none).
  3. Pastes VALUES: plant names, unit, flag and H:BM data from the current
     block into the previous block, plus the 'Expired Subsidies' row.
     Names are copied too so current and previous are row-aligned by
     construction (the delta formulas compare by row position).
  4. Stamps the previous-block label (E318).
  5. Reads the previous block back and verifies it equals what was read from
     the current block, cell for cell (type-sensitive).
  6. Writes a sidecar CSV per tab keyed by plant name, so QA can join on name
     rather than depend on row offsets, and a small JSON metadata file.

Standalone use (mostly for a dry run / checking a workbook):
    python snapshot_totals.py --res-db "<...>.xlsb" --snapshot-dir "<...>\\working\\snapshots" --dry-run

In the normal pipeline it is called from local_excel_update.py (update_res_db),
on the already-open workbook, just before the first paste.

The module has no Windows-only imports at load time, so the planning/layout
logic can be imported and tested anywhere; only the CLI needs pywin32.
"""
import argparse
import csv
import json
import re
import sys
import time
from datetime import datetime
from pathlib import Path

# ---- Excel constants -------------------------------------------------------
XL_CALC_MANUAL = -4135
XL_PASTE_VALUES = -4163

# ---- Layout (1-indexed). Identical on both tabs; verified against the
# Q4_2026 workbook. Re-verify (check_anchors does this at run time) if the
# sheets are ever restructured. -----------------------------------------------
COL_B, COL_D, COL_E, COL_F, COL_H, COL_BM = 2, 4, 5, 6, 8, 65
YEAR_ROW = 5                      # H5:BM5 = calendar years
CUR_FIRST, CUR_TOTAL, CUR_EXTRA = 11, 315, 316   # 315 = 'TOTAL won'; 316 = expired-subsidies row
PREV_FIRST = 323
ROW_OFFSET = PREV_FIRST - CUR_FIRST              # 312
PREV_TOTAL, PREV_EXTRA = CUR_TOTAL + ROW_OFFSET, CUR_EXTRA + ROW_OFFSET   # 627, 628
LABEL_ROW, LABEL_COL = 318, COL_E                # 'Updated: dd/mm/yyyy (to Qn yyyy final)'
SECTION_CELL = (318, 3)                          # C318 = 'Previous scenario'

TABS = {
    'capacity': dict(sheet='TOTAL-PLANT CAPACITIES', unit='MW',
                     prev_name_cols=(COL_D,), delta_first=635),
    # On the generation tab the previous block also carries the name in col B
    # (col A is an =IF(B=D,0,1) check), so both are refreshed.
    'generation': dict(sheet='TOTAL-PLANT GENERATION', unit='MWh',
                       prev_name_cols=(COL_B, COL_D), delta_first=637),
}

_ERR_NAMES = {-2146826281: '#DIV/0!', -2146826246: '#N/A', -2146826259: '#NAME?',
              -2146826288: '#NULL!', -2146826252: '#NUM!', -2146826265: '#REF!',
              -2146826273: '#VALUE!'}


class SnapshotError(SystemExit):
    """Raised for anything that must stop the run before the workbook is touched."""


# ---- COM busy handling -------------------------------------------------------
# Excel refuses COM calls (RPC_E_CALL_REJECTED) while it is busy, e.g. still
# recalculating a big workbook. Wait for it and retry instead of crashing.
RPC_REJECTED = -2147418111


def _rejected(e):
    return bool(getattr(e, 'args', None)) and e.args[0] == RPC_REJECTED


def com_retry(fn, tries=120, delay=1.0):
    """Call fn(); if Excel says it is busy, wait and retry (up to ~tries*delay seconds)."""
    for i in range(tries):
        try:
            return fn()
        except Exception as e:  # noqa: BLE001 - pywintypes.com_error is not importable off-Windows
            if _rejected(e) and i < tries - 1:
                time.sleep(delay)
                continue
            raise


def wait_until_ready(excel, timeout=900, log=print):
    """Block until Excel has finished calculating and accepts input."""
    t0, warned = time.time(), False
    while time.time() - t0 < timeout:
        try:
            if excel.CalculationState == 0 and excel.Ready:   # 0 = xlDone
                return
        except AttributeError:      # fake/other host without these properties
            return
        except Exception as e:  # noqa: BLE001
            if not _rejected(e):
                raise
        if not warned and time.time() - t0 > 5:
            log('  Excel is busy - waiting for it to finish ...')
            warned = True
        time.sleep(1)
    raise SnapshotError(f'Excel was still busy after {timeout}s. Check for a dialog box or a stuck '
                        'EXCEL.EXE (run with --show-excel to see it).')


# ---- small helpers ---------------------------------------------------------
def col_letter(n):
    s = ''
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def is_err(v):
    return isinstance(v, int) and not isinstance(v, bool) and v < -2146800000


def _grid(rng):
    """Range.Value2 -> list of row lists (COM returns a scalar for 1 cell)."""
    v = com_retry(lambda: rng.Value2)
    if isinstance(v, tuple):
        return [list(r) for r in v]
    return [[v]]


def _rect(ws, r1, c1, r2, c2):
    return com_retry(lambda: ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c2)))


def _norm(v):
    return None if v == '' else v


def _same(a, b):
    a, b = _norm(a), _norm(b)
    if a is None or b is None:
        return a is None and b is None
    if isinstance(a, str) != isinstance(b, str):
        return False
    return a == b


def cycle_tag(path_or_stem):
    """'RES Database Central-8z-Q4_2026[.xlsb]' -> 'Q4 2026' (or None)."""
    m = re.search(r'(Q[1-4])[_ ](\d{4})', Path(str(path_or_stem)).stem)
    return f'{m.group(1)} {m.group(2)}' if m else None


def default_label(source_name, today=None):
    tag = cycle_tag(source_name)
    if not tag:
        raise SnapshotError(
            f'Cannot work out the cycle tag from "{source_name}" (expected e.g. Q4_2026 in the '
            'filename). Pass an explicit label, e.g. --snapshot-label "Updated: 11/12/2026 (to Q4 2026 final)".')
    d = (today or datetime.now()).strftime('%d/%m/%Y')
    return f'Updated: {d} (to {tag} final)'


# ---- phase 1: checks and reads (no writes) ---------------------------------
def check_anchors(ws, cfg):
    problems = []

    def expect(r, c, pred, what):
        v = com_retry(lambda: ws.Cells(r, c).Value2)
        if not pred(v):
            problems.append(f'{col_letter(c)}{r}: expected {what}, found {v!r}')

    expect(9, COL_D, lambda v: v == 'Plant', "'Plant'")
    expect(YEAR_ROW, COL_H, lambda v: isinstance(v, float) and 1990 < v < 2100, 'a year')
    expect(YEAR_ROW, COL_BM, lambda v: isinstance(v, float) and 1990 < v < 2100, 'a year')
    expect(CUR_TOTAL, COL_D, lambda v: v == 'TOTAL won', "'TOTAL won'")
    expect(PREV_TOTAL, COL_D, lambda v: v == 'TOTAL won', "'TOTAL won'")
    expect(*SECTION_CELL, lambda v: isinstance(v, str) and 'previous scenario' in v.lower(),
           "'Previous scenario'")
    if problems:
        raise SnapshotError(
            f"Layout of '{cfg['sheet']}' is not what the snapshot expects - nothing was written.\n  "
            + '\n  '.join(problems)
            + '\nRows may have been inserted/deleted. Re-check references/snapshot_layout.md and the '
              'constants at the top of snapshot_totals.py.')


def read_tab(ws, cfg):
    """Read everything the snapshot needs from the current block (and the
    delta block's names) as plain Python values."""
    block = _grid(_rect(ws, CUR_FIRST, COL_D, CUR_EXTRA, COL_BM))   # D..BM, rows 11..316
    years = [int(y) for y in _grid(_rect(ws, YEAR_ROW, COL_H, YEAR_ROW, COL_BM))[0]]
    n = CUR_TOTAL - CUR_FIRST + 1
    delta_names = [r[0] for r in _grid(_rect(ws, cfg['delta_first'], COL_D,
                                              cfg['delta_first'] + n - 1, COL_D))]
    return dict(block=block, years=years, delta_names=delta_names,
                integrity=com_retry(lambda: ws.Cells(3, 3).Value2))


def find_errors(block):
    out = []
    for i, row in enumerate(block):
        for j, v in enumerate(row):
            if is_err(v):
                out.append(f'{col_letter(COL_D + j)}{CUR_FIRST + i} {_ERR_NAMES.get(v, v)}')
    return out


def alignment_report(block, delta_names):
    """Informational: does the delta block's name column line up row-for-row with
    the current block? (It is typed, not linked, so it can drift.)"""
    n = CUR_TOTAL - CUR_FIRST + 1
    bad = []
    for i in range(n):
        cur, dl = _norm(block[i][0]), _norm(delta_names[i])
        if cur != dl:
            bad.append((CUR_FIRST + i, cur, dl))
    return bad


def duplicate_names(block):
    seen, dup = {}, set()
    for i in range(CUR_TOTAL - CUR_FIRST + 1):
        nm = _norm(block[i][0])
        if nm is None:
            continue
        if nm in seen:
            dup.add(nm)
        seen[nm] = True
    return sorted(dup)


# ---- phase 2: writes -------------------------------------------------------
def _paste_values(src, dst):
    com_retry(src.Copy)
    com_retry(lambda: dst.PasteSpecial(XL_PASTE_VALUES))


def write_previous(ws, cfg, label):
    # names (+ generation's col B)
    src_names = _rect(ws, CUR_FIRST, COL_D, CUR_TOTAL, COL_D)
    for c in cfg['prev_name_cols']:
        _paste_values(src_names, _rect(ws, PREV_FIRST, c, PREV_TOTAL, c))
    # unit, flag, H:BM data
    _paste_values(_rect(ws, CUR_FIRST, COL_F, CUR_TOTAL, COL_BM),
                  _rect(ws, PREV_FIRST, COL_F, PREV_TOTAL, COL_BM))
    # 'Expired Subsidies' row (values only; its label in col D is left alone)
    _paste_values(_rect(ws, CUR_EXTRA, COL_H, CUR_EXTRA, COL_BM),
                  _rect(ws, PREV_EXTRA, COL_H, PREV_EXTRA, COL_BM))
    com_retry(lambda: setattr(ws.Application, 'CutCopyMode', False))
    old = com_retry(lambda: ws.Cells(LABEL_ROW, LABEL_COL).Value2)
    com_retry(lambda: setattr(ws.Cells(LABEL_ROW, LABEL_COL), 'Value2', label))
    return old


# ---- phase 3: verify + sidecar ---------------------------------------------
def verify_previous(ws, cfg, block):
    """Read the previous block back; it must equal the current block as read
    before the copy. Returns a list of mismatch descriptions."""
    bad = []

    def cmp(r0, c0, rows, cols, src_r, src_c):
        got = _grid(_rect(ws, r0, c0, r0 + rows - 1, c0 + cols - 1))
        for i in range(rows):
            for j in range(cols):
                want = block[src_r + i][src_c + j]
                if not _same(got[i][j], want):
                    bad.append(f'{col_letter(c0 + j)}{r0 + i}: {got[i][j]!r} != {want!r}')

    n = CUR_TOTAL - CUR_FIRST + 1
    for c in cfg['prev_name_cols']:
        cmp(PREV_FIRST, c, n, 1, 0, 0)                                    # names
    cmp(PREV_FIRST, COL_F, n, COL_BM - COL_F + 1, 0, COL_F - COL_D)       # F:BM
    cmp(PREV_EXTRA, COL_H, 1, COL_BM - COL_H + 1, CUR_EXTRA - CUR_FIRST, COL_H - COL_D)
    return bad


def write_sidecar(snapshot_dir, stem, key, cfg, data):
    """Wide CSV keyed by plant name: sheet_row, plant, plant_mask, unit, flag, <years...>."""
    snapshot_dir = Path(snapshot_dir)
    snapshot_dir.mkdir(parents=True, exist_ok=True)
    path = snapshot_dir / f'{stem}__snapshot_{key}.csv'
    block, years = data['block'], data['years']
    with open(path, 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.writer(f)
        w.writerow(['sheet_row', 'plant', 'plant_mask', 'unit', 'flag'] + years)
        for i, row in enumerate(block):
            vals = row[COL_H - COL_D:]
            if all(_norm(v) is None for v in vals) and _norm(row[0]) is None:
                continue
            cells = [_ERR_NAMES.get(v, '#ERR') if is_err(v) else ('' if v is None else v) for v in vals]
            w.writerow([CUR_FIRST + i, _norm(row[0]) or '', _norm(row[1]) or '',
                        _norm(row[COL_F - COL_D]) or '', _norm(row[COL_F - COL_D + 1]) or ''] + cells)
    return path


# ---- entry point used by local_excel_update.py -----------------------------
def snapshot(wb, source_name, label=None, snapshot_dir=None, dry_run=False, log=print):
    """Run the whole snapshot on an open workbook. Returns a summary dict.
    Raises SnapshotError (a SystemExit) before any write if a check fails."""
    stem = Path(source_name).stem
    if stem.lower().endswith('- updated'):
        raise SnapshotError(
            f'"{source_name}" looks like an already-updated workbook. Snapshotting it would overwrite '
            'the previous-scenario baseline with post-update numbers and zero out every delta. '
            'Run from the original file in files_to_update\\.')
    label = label or default_label(source_name)
    excel = wb.Application
    wait_until_ready(excel, log=log)
    prev_calc = com_retry(lambda: excel.Calculation)
    summary = {'label': label, 'source': str(source_name), 'dry_run': dry_run, 'tabs': {}}
    try:
        com_retry(lambda: setattr(excel, 'Calculation', XL_CALC_MANUAL))
        log('  recalculating workbook so the snapshot copies current values ...')
        com_retry(excel.CalculateFull)
        wait_until_ready(excel, log=log)

        # phase 1 - everything is checked before anything is written
        reads, errors = {}, []
        for key, cfg in TABS.items():
            ws = com_retry(lambda: wb.Sheets(cfg['sheet']))
            check_anchors(ws, cfg)
            reads[key] = read_tab(ws, cfg)
            errors += [f"{cfg['sheet']}!{e}" for e in find_errors(reads[key]['block'])]
        if errors:
            raise SnapshotError(
                f'{len(errors)} Excel error value(s) in the current block - not using it as a baseline. '
                'Nothing was written.\n  ' + '\n  '.join(errors[:20])
                + ('\n  ...' if len(errors) > 20 else ''))

        for key, cfg in TABS.items():
            data = reads[key]
            names = [r[0] for r in data['block'][:CUR_TOTAL - CUR_FIRST + 1] if _norm(r[0]) is not None]
            tab = {'sheet': cfg['sheet'], 'plants_rows': len(names),
                   'integrity_cell_C3': data['integrity'],
                   'duplicate_plant_names': duplicate_names(data['block']),
                   'delta_name_misalignments': [list(x) for x in
                                                alignment_report(data['block'], data['delta_names'])]}
            if _norm(data['integrity']) != 'All tests passed!':
                log(f"  WARNING: {cfg['sheet']}!C3 reads {data['integrity']!r}, not 'All tests passed!' "
                    '- the baseline being saved already fails its own integrity check.')
            if tab['duplicate_plant_names']:
                log(f"  WARNING: duplicate plant names in {cfg['sheet']} (joins on name are ambiguous): "
                    f"{tab['duplicate_plant_names']}")
            if tab['delta_name_misalignments']:
                log(f"  note: {cfg['sheet']}: delta block's plant names disagree with the current block on "
                    f"{len(tab['delta_name_misalignments'])} row(s) (pre-existing; first few: "
                    f"{tab['delta_name_misalignments'][:3]})")
            summary['tabs'][key] = tab

        if snapshot_dir:
            for key, cfg in TABS.items():
                p = write_sidecar(snapshot_dir, stem, key, cfg, reads[key])
                summary['tabs'][key]['sidecar'] = str(p)
                log(f'  sidecar: {p}')

        if dry_run:
            log(f'  DRY RUN - would stamp previous-scenario label as: {label!r}; no workbook cells written.')
        else:
            # phase 2 + 3
            for key, cfg in TABS.items():
                ws = com_retry(lambda: wb.Sheets(cfg['sheet']))
                old = write_previous(ws, cfg, label)
                bad = verify_previous(ws, cfg, reads[key]['block'])
                if bad:
                    raise SnapshotError(
                        f"Verification FAILED on {cfg['sheet']}: previous block differs from the current "
                        f'block it was copied from ({len(bad)} cell(s)). Do not use this output.\n  '
                        + '\n  '.join(bad[:15]))
                summary['tabs'][key]['old_label'] = old
                log(f"  {cfg['sheet']}: copied current -> previous scenario and verified "
                    f"({CUR_TOTAL - CUR_FIRST + 1} rows x {COL_BM - COL_H + 1} years). "
                    f'Label: {old!r} -> {label!r}')
        if snapshot_dir:
            meta = Path(snapshot_dir) / f'{stem}__snapshot_meta.json'
            meta.write_text(json.dumps(
                dict(summary, taken_at=datetime.now().isoformat(timespec='seconds')),
                indent=2, default=str), encoding='utf-8')
    finally:
        try:   # best effort: never let cleanup mask the original error
            com_retry(lambda: setattr(excel, 'Calculation', prev_calc), tries=10)
        except Exception as e:  # noqa: BLE001
            log(f'  (could not restore calculation mode: {e})')
    return summary


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--res-db', required=True, help='RES Database .xlsb (the PREVIOUS cycle\'s file)')
    ap.add_argument('--snapshot-dir', help='Where to write the sidecar CSVs + metadata JSON')
    ap.add_argument('--label', help='Previous-scenario label; default "Updated: <today> (to <Qn yyyy> final)"')
    ap.add_argument('--out-dir', default='.', help='Where to save "<name> - snapshot.xlsb" (not with --dry-run)')
    ap.add_argument('--show-excel', action='store_true', help='Make Excel visible (to spot dialogs when debugging)')
    ap.add_argument('--dry-run', action='store_true', help='Check + write sidecars only; do not touch/save the workbook')
    args = ap.parse_args()
    try:
        import win32com.client as win32
    except ImportError:
        sys.exit('This script requires pywin32 (pip install pywin32) and a local Excel.')
    excel = win32.DispatchEx('Excel.Application')
    excel.Visible, excel.DisplayAlerts, excel.AskToUpdateLinks = args.show_excel, False, False
    try:
        src = Path(args.res_db)
        wb = excel.Workbooks.Open(str(src.resolve()), UpdateLinks=0)
        try:
            snapshot(wb, src.name, label=args.label, snapshot_dir=args.snapshot_dir, dry_run=args.dry_run)
            if not args.dry_run:
                out = Path(args.out_dir) / f'{src.stem} - snapshot{src.suffix}'
                out.parent.mkdir(parents=True, exist_ok=True)
                wb.SaveAs(str(out.resolve()), FileFormat=50)
                print(f'  saved {out}')
        finally:
            try:
                com_retry(lambda: wb.Close(SaveChanges=False), tries=30)
            except Exception as e:  # noqa: BLE001
                print(f'  (could not close workbook cleanly: {e})')
    finally:
        try:
            com_retry(excel.Quit, tries=30)
        except Exception as e:  # noqa: BLE001
            print(f'  (could not quit Excel cleanly - check Task Manager for EXCEL.EXE: {e})')


if __name__ == '__main__':
    main()
