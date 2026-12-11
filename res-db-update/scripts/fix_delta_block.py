#!/usr/bin/env python3
"""
fix_delta_block.py - rebuild the "Delta to previous" blocks on TOTAL-PLANT
CAPACITIES / TOTAL-PLANT GENERATION so every delta cell is a live, name-based
formula:

    =N(INDEX(<year col>$11:$316, MATCH($D<row>, $D$11:$D$316, 0)))
    -N(INDEX(<year col>$323:$628, MATCH($D<row>, $D$323:$D$628, 0)))

i.e. "current minus previous for the plant named in this row's label". This
replaces hard-coded years, off-by-one row references and #REF! cells, and a
wrong row can no longer silently compare two different plants: a label that is
not found gives #N/A, which is visible.

Rows are NEVER inserted, moved or deleted, so every chart that reads a fixed
delta row keeps working. Only cells H:BM of audited rows (and, where noted,
the label) change.

Per delta row the plan is one of:
  rebuild            label matches exactly one plant in the current AND previous block
  relabel+rebuild    label is stale, but the row's own formula points at ONE plant that
                     has the same name in current and previous: relabel to that name
  skip               blank label, duplicate label, wildcard characters in the label, or
                     no safe match - left untouched and listed for a human decision

DRY RUN by default (workbook opened read-only; plan + report written, nothing changed).
--apply writes to the workbook, recalculates, re-audits, runs a live-formula test
(temporarily changes one previous-block cell and checks the delta moves, then restores
it), and saves "<name> - delta fixed.xlsb" to --out-dir. The input file is never modified.
A change log (old -> new for every cell) is written next to the plan.

Usage:
    python fix_delta_block.py --res-db "<...>.xlsb" --report-dir "<...>\\working\\audit"            (dry run)
    python fix_delta_block.py --res-db "<...>.xlsb" --report-dir "<...>\\working\\audit" ^
           --out-dir "<...>\\updated_files" --apply
"""
import argparse
import csv
import sys
from collections import Counter
from pathlib import Path

import audit_delta_block as ad
import snapshot_totals as st
from snapshot_totals import (COL_B, COL_BM, COL_D, COL_H, CUR_EXTRA, CUR_FIRST, PREV_EXTRA, PREV_FIRST, TABS,
                             col_letter, com_retry, wait_until_ready)

WILDCARDS = set('*?~')


def delta_formula(row):
    """A1 formula for column H of `row`; assigning it to H:BM fills across (relative columns)."""
    h = col_letter(COL_H)
    return (f'=N(INDEX({h}${CUR_FIRST}:{h}${CUR_EXTRA},MATCH($D{row},$D${CUR_FIRST}:$D${CUR_EXTRA},0)))'
            f'-N(INDEX({h}${PREV_FIRST}:{h}${PREV_EXTRA},MATCH($D{row},$D${PREV_FIRST}:$D${PREV_EXTRA},0)))')


def plan_tab(res, clear_spacers=False):
    """Decide an action for every non-empty delta row. Pure function of the audit result.

    clear_spacers: also clear label-less rows whose cells are all formulas that evaluate to
    errors (leftovers of deleted rows). Off by default: inspect those rows first."""
    rows = [r for r in res['rows'] if r['structure'] != 'empty']
    labels = Counter(r['label'] for r in rows if r['label'])
    cc, pc = res['cur_name_counts'], res['prev_name_counts']
    # A duplicated label has one genuine row (its own formula points at that plant) and strays.
    winner = {}
    for L, n in labels.items():
        if n > 1:
            cands = [r['delta_row'] for r in rows if r['label'] == L and r.get('cur_ref_name') == L]
            if len(cands) == 1:
                winner[L] = cands[0]
    plan, used = [], set(l for l in labels)
    for r in rows:
        L = r['label']
        base = dict(sheet=res['sheet'], delta_row=r['delta_row'], label=L, new_label='',
                    was=r['structure'] + ('/' + r['values'] if r['values'] not in ('match',) else ''))
        if not L:
            if clear_spacers and r['structure'].startswith('error'):
                plan.append(dict(base, action='clear', why='label-less row whose cells are all errors')); continue
            why = 'blank label' + (' (all cells are errors; re-run with --clear-error-spacers once you have '
                                   'looked at it)' if r['structure'].startswith('error') else '')
            plan.append(dict(base, action='skip', why=why)); continue
        if labels[L] > 1 and winner.get(L) != r['delta_row']:
            why = ("stray duplicate: its formula points at '%s', row %s is the genuine one"
                   % (r.get('cur_ref_name') or 'nothing', winner[L])) if L in winner \
                else 'duplicate label in the delta block'
            plan.append(dict(base, action='skip', why=why)); continue
        if WILDCARDS & set(L):
            plan.append(dict(base, action='skip', why='label contains * ? or ~ (breaks MATCH)')); continue
        if cc.get(L) == 1 and pc.get(L) == 1:
            plan.append(dict(base, action='rebuild', why='')); continue
        tgt = r.get('cur_ref_name')
        same_in_prev = tgt and tgt == r.get('prev_ref_name') and pc.get(tgt) == 1
        # previous block still carries an old name for this plant: the snapshot refreshes it
        prev_pending = tgt and not pc.get(tgt) and r.get('prev_ref_name') != tgt
        if (tgt and cc.get(tgt) == 1 and (same_in_prev or prev_pending)
                and tgt not in used and not (WILDCARDS & set(tgt))):
            used.add(tgt)
            why = f"formula already points at '{tgt}'"
            if prev_pending:
                why += (f" (previous block still has '{r.get('prev_ref_name')}' there; shows #N/A "
                        'until the snapshot refreshes it)')
            plan.append(dict(base, action='relabel+rebuild', new_label=tgt, why=why)); continue
        plan.append(dict(base, action='skip', why='label matches no unique plant and the formula gives no safe hint'))
    return plan


def plan_summary(plan):
    c = Counter(p['action'] for p in plan)
    return dict(c)


def write_plan(plans, report_dir, stem, current_missing):
    report_dir = Path(report_dir)
    report_dir.mkdir(parents=True, exist_ok=True)
    with open(report_dir / f'delta_fix_{stem}_plan.csv', 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.DictWriter(f, fieldnames=['sheet', 'delta_row', 'label', 'action', 'new_label', 'was', 'why'])
        w.writeheader()
        for p in plans:
            w.writerows(p_ for p_ in p)
    L = [f'# Delta fix plan: {stem}', '']
    for p, miss in zip(plans, current_missing):
        L += [f"## {p[0]['sheet'] if p else ''}", '', '- ' + ', '.join(f'{k}: {v}' for k, v in plan_summary(p).items()), '']
        for title, pred in (('Relabelled', lambda x: x['action'] == 'relabel+rebuild'),
                            ('Cleared (--clear-error-spacers)', lambda x: x['action'] == 'clear'),
                            ('Left untouched (needs a human decision)', lambda x: x['action'] == 'skip')):
            hits = [x for x in p if pred(x)]
            if hits:
                L.append(f'### {title} ({len(hits)})')
                for x in hits:
                    L.append(f"- row {x['delta_row']} `{x['label']}`" +
                             (f" -> `{x['new_label']}`" if x['new_label'] else '') + f": {x['why']} (was: {x['was']})")
                L.append('')
        if miss:
            L += [f'### Current plants with no delta row - NOT added (rows are never inserted, to keep chart references)'
                  f' ({len(miss)})'] + [f'- current row {r} `{n}`' for r, n in miss] + ['']
    out = report_dir / f'delta_fix_{stem}_plan.md'
    out.write_text('\n'.join(L), encoding='utf-8')
    return out


def apply_tab(ws, cfg, plan, log_rows):
    last_col = COL_BM
    for p in plan:
        if p['action'] == 'skip':
            continue
        r = p['delta_row']
        rng = st._rect(ws, r, COL_H, r, last_col)
        old = com_retry(lambda: rng.Formula)
        old = list(old[0]) if isinstance(old, tuple) else [old]
        if p['action'] == 'clear':
            for j, o in enumerate(old):
                log_rows.append([cfg['sheet'], f'{col_letter(COL_H + j)}{r}', o, '(cleared)'])
            com_retry(rng.ClearContents)
            continue
        if p['action'] == 'relabel+rebuild':
            for c in sorted({COL_D, COL_B}):
                cell = com_retry(lambda: ws.Cells(r, c))
                cur = com_retry(lambda: cell.Value2)
                if cur == p['label']:
                    log_rows.append([cfg['sheet'], f'{col_letter(c)}{r}', cur, p['new_label']])
                    com_retry(lambda: setattr(cell, 'Value2', p['new_label']))
        new_f = delta_formula(r)
        com_retry(lambda: setattr(rng, 'Formula', new_f))
        for j, o in enumerate(old):
            log_rows.append([cfg['sheet'], f'{col_letter(COL_H + j)}{r}', o,
                             new_f if j == 0 else '(filled across from H)'])


def live_test(wb, key, cfg, plan, excel, log=print):
    """Prove the new formulas are live: nudge one previous-block cell, expect the delta to move
    by exactly that amount (and the matching TOTAL row too, if it is in the plan), then restore."""
    ws = com_retry(lambda: wb.Sheets(cfg['sheet']))
    names = [r[0] for r in st._grid(st._rect(ws, PREV_FIRST, COL_D, PREV_EXTRA, COL_D))]
    rb = [p for p in plan if p['action'] in ('rebuild', 'relabel+rebuild')
          and (p['new_label'] or p['label']) in names
          and not (p['new_label'] or p['label']).startswith(('TOTAL', 'Total'))]
    if not rb:
        return
    target = rb[len(rb) // 2]
    name = target['new_label'] or target['label']
    prow = PREV_FIRST + names.index(name)
    crow = CUR_FIRST + [r[0] for r in st._grid(st._rect(ws, CUR_FIRST, COL_D, CUR_EXTRA, COL_D))].index(name)
    col = COL_H + 20
    pc, cc, dc = ws.Cells(prow, col), ws.Cells(crow, col), ws.Cells(target['delta_row'], col)
    old = com_retry(lambda: pc.Value2)
    try:
        com_retry(lambda: setattr(pc, 'Value2', (old or 0.0) + 1000.0))
        com_retry(excel.CalculateFull); wait_until_ready(excel)
        got = com_retry(lambda: dc.Value2)
        want = (com_retry(lambda: cc.Value2) or 0.0) - ((old or 0.0) + 1000.0)
        if not ad.values_match(got, want):
            raise SystemExit(f'LIVE TEST FAILED on {cfg["sheet"]}!{col_letter(col)}{target["delta_row"]} '
                             f'({name}): delta {got!r}, expected {want!r}. Not saving.')
        log(f'  live test ok on {cfg["sheet"]} ({name}): delta moved to {got:.1f} as expected')
    finally:
        com_retry(lambda: setattr(pc, 'Value2', old))
        com_retry(excel.CalculateFull); wait_until_ready(excel)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--res-db', required=True)
    ap.add_argument('--report-dir', required=True, help='Where the plan/report/change log go')
    ap.add_argument('--out-dir', help='Where to save "<name> - delta fixed.xlsb" (required with --apply)')
    ap.add_argument('--apply', action='store_true', help='Write the fix (default is a dry run)')
    ap.add_argument('--clear-error-spacers', action='store_true',
                    help='Also clear label-less delta rows whose cells are all errors (inspect them first)')
    ap.add_argument('--show-excel', action='store_true')
    args = ap.parse_args()
    if args.apply and not args.out_dir:
        sys.exit('--apply needs --out-dir (the input file is never overwritten).')
    try:
        import win32com.client as win32
    except ImportError:
        sys.exit('This script requires pywin32 (pip install pywin32) and a local Excel.')
    excel = win32.DispatchEx('Excel.Application')
    excel.Visible, excel.DisplayAlerts, excel.AskToUpdateLinks = args.show_excel, False, False
    src = Path(args.res_db)
    try:
        wb = excel.Workbooks.Open(str(src.resolve()), UpdateLinks=0, ReadOnly=not args.apply)
        try:
            wait_until_ready(excel)
            if args.apply:
                com_retry(lambda: setattr(excel, 'Calculation', st.XL_CALC_MANUAL))
            audits, plans, change_log = [], [], []
            for key, cfg in TABS.items():
                print(f"  auditing {cfg['sheet']} ...")
                ws = com_retry(lambda: wb.Sheets(cfg['sheet']))
                a = ad.audit_tab(ws, key, cfg)
                audits.append(a)
                plans.append(plan_tab(a, clear_spacers=args.clear_error_spacers))
                print(f"    plan: {plan_summary(plans[-1])}")
            md = write_plan(plans, args.report_dir, src.stem, [a['current_plants_without_delta_row'] for a in audits])
            print(f'  plan report: {md}')
            if not args.apply:
                print('  DRY RUN - nothing written. Re-run with --apply --out-dir <dir> to make the changes.')
                return
            for (key, cfg), plan in zip(TABS.items(), plans):
                ws = com_retry(lambda: wb.Sheets(cfg['sheet']))
                apply_tab(ws, cfg, plan, change_log)
                print(f"  {cfg['sheet']}: rewrote {sum(p['action'] in ('rebuild', 'relabel+rebuild') for p in plan)} delta rows, cleared {sum(p['action'] == 'clear' for p in plan)}")
            print('  recalculating ...')
            com_retry(excel.CalculateFull); wait_until_ready(excel)
            for (key, cfg), plan in zip(TABS.items(), plans):
                live_test(wb, key, cfg, plan, excel)
            print('  re-auditing the fixed workbook ...')
            results = [ad.audit_tab(com_retry(lambda: wb.Sheets(c['sheet'])), k, c) for k, c in TABS.items()]
            for r in results:
                print(f"    {r['sheet']}: {ad.summarise(r)}")
            ad.write_outputs(results, args.report_dir, src.stem + ' (after fix)')
            with open(Path(args.report_dir) / f'delta_fix_{src.stem}_changes.csv', 'w', newline='',
                      encoding='utf-8-sig') as f:
                w = csv.writer(f)
                w.writerow(['sheet', 'cell', 'old', 'new'])
                w.writerows(change_log)
            out = Path(args.out_dir) / f'{src.stem} - delta fixed{src.suffix}'
            out.parent.mkdir(parents=True, exist_ok=True)
            com_retry(lambda: setattr(excel, 'Calculation', -4105))
            wb.SaveAs(str(out.resolve()), FileFormat=50)
            print(f'  saved {out}\n  change log: {Path(args.report_dir) / f"delta_fix_{src.stem}_changes.csv"}')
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
