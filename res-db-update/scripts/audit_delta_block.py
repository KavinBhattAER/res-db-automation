#!/usr/bin/env python3
"""
audit_delta_block.py - READ-ONLY audit of the "Delta to previous" blocks on
TOTAL-PLANT CAPACITIES and TOTAL-PLANT GENERATION.

Nothing is written to the workbook (it is opened read-only and closed unsaved).
Needs Excel + pywin32 because the delta formulas are shared formulas that no
Python .xlsb library can decode.

For every labelled row of each delta block it checks two independent things:

  STRUCTURE (from the formulas, read as R1C1 so relative offsets are visible)
    * hard-coded cells (no formula) - reported as column ranges
    * error values / #REF! in the formula text
    * formulas that differ from the row's most common formula
    * for "direct" formulas (one current-block ref, one previous-block ref):
      does the current row it points at, and the previous row it points at,
      carry the same plant name as the row's own label?

  VALUES (independent of how the formula is written)
    * find the plant by NAME in the current and previous blocks and compare
      delta == current - previous, for every year column H:BM

It also lists current-block plants that have no row in the delta block (their
changes would be invisible there) and delta labels that match no current plant.

Outputs (in --out-dir): delta_audit_<stem>.md (read this), delta_audit_<stem>.csv
(one line per delta row) and delta_audit_<stem>.json.

Usage:
    python audit_delta_block.py --res-db "<...>.xlsb" --out-dir "<...>\\working\\audit"
"""
import argparse
import csv
import json
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

import snapshot_totals as st
from snapshot_totals import (COL_BM, COL_D, COL_H, CUR_EXTRA, CUR_FIRST, PREV_EXTRA, PREV_FIRST,
                             TABS, col_letter, com_retry, is_err, wait_until_ready)

TOL_ABS, TOL_REL = 1e-6, 1e-9
_REF = re.compile(r"(?<![A-Za-z0-9_])(!?)R(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?(?![A-Za-z0-9_(])")


# ---- pure helpers (unit-tested) ----------------------------------------------
def col_ranges(cols):
    """[8,9,10,12] -> 'H:J, L'"""
    out, cols = [], sorted(set(cols))
    i = 0
    while i < len(cols):
        j = i
        while j + 1 < len(cols) and cols[j + 1] == cols[j] + 1:
            j += 1
        out.append(col_letter(cols[i]) if i == j else f'{col_letter(cols[i])}:{col_letter(cols[j])}')
        i = j + 1
    return ', '.join(out)


def is_formula(v):
    return isinstance(v, str) and v.startswith('=')


def refs_in(formula, row):
    """Absolute row numbers of same-sheet references in an R1C1 formula, plus a
    flag for references to other sheets."""
    rows, other = [], False
    for m in _REF.finditer(formula):
        if m.group(1) == '!':
            other = True
            continue
        r = m.group(2)
        if r is None:
            rows.append(row)
        elif r.startswith('['):
            rows.append(row + int(r[1:-1]))
        else:
            rows.append(int(r))
    return rows, other


def _num(v):
    return 0.0 if v is None or v == '' else v


def values_match(a, b):
    a, b = _num(a), _num(b)
    if is_err(a) or is_err(b) or isinstance(a, str) or isinstance(b, str):
        return a == b
    return abs(a - b) <= TOL_ABS + TOL_REL * max(abs(a), abs(b))


def _name(v):
    return None if v in (None, '') else str(v).strip()


# ---- reading ---------------------------------------------------------------
def _grid_f(ws, r1, c1, r2, c2):
    rng = st._rect(ws, r1, c1, r2, c2)
    v = com_retry(lambda: rng.FormulaR1C1)
    return [list(r) for r in v] if isinstance(v, tuple) else [[v]]


def delta_last_row(names, first):
    """Last audited row = the first 'TOTAL won' at/after the delta block start."""
    for i, n in enumerate(names):
        if n == 'TOTAL won':
            return first + i
    raise SystemExit("Could not find 'TOTAL won' in the delta block - layout changed; audit needs updating.")


def audit_tab(ws, key, cfg, scan_to=1000):
    first = cfg['delta_first']
    n_all = scan_to - first + 1
    dv = st._grid(st._rect(ws, first, COL_D, scan_to, COL_BM))
    last = delta_last_row([_name(r[0]) for r in dv], first)
    n = last - first + 1
    dv = dv[:n]
    df = _grid_f(ws, first, COL_D, last, COL_BM)
    cv = st._grid(st._rect(ws, CUR_FIRST, COL_D, CUR_EXTRA, COL_BM))
    pv = st._grid(st._rect(ws, PREV_FIRST, COL_D, PREV_EXTRA, COL_BM))
    cur_idx = defaultdict(list)
    prev_idx = defaultdict(list)
    for i, r in enumerate(cv):
        if _name(r[0]):
            cur_idx[_name(r[0])].append(CUR_FIRST + i)
    for i, r in enumerate(pv):
        if _name(r[0]):
            prev_idx[_name(r[0])].append(PREV_FIRST + i)
    ncol = COL_BM - COL_H + 1
    off = COL_H - COL_D

    rows_out, delta_names = [], set()
    for i in range(n):
        r = first + i
        label = _name(dv[i][0])
        fcells = df[i][off:off + ncol]
        vcells = dv[i][off:off + ncol]
        rec = dict(sheet=cfg['sheet'], delta_row=r, label=label or '')
        if label:
            delta_names.add(label)
        if not any(v not in (None, '') for v in vcells) and not any(is_formula(f) for f in fcells):
            rec.update(structure='empty', values='n/a')
            rows_out.append(rec)
            continue
        # ---- structure
        hard = [COL_H + j for j, f in enumerate(fcells) if not is_formula(f) and f not in (None, '')]
        blank = [COL_H + j for j, f in enumerate(fcells) if f in (None, '')]
        forms = [f for f in fcells if is_formula(f)]
        errs = [COL_H + j for j, v in enumerate(vcells) if is_err(v)]
        mode = Counter(forms).most_common(1)[0][0] if forms else None
        odd = [COL_H + j for j, f in enumerate(fcells) if is_formula(f) and f != mode]
        rec.update(hardcoded_cols=col_ranges(hard), blank_cols=col_ranges(blank),
                   error_cols=col_ranges(errs), differs_from_row_pattern=col_ranges(odd),
                   pattern=mode or '')
        if not forms:
            structure = 'hardcoded_all'
        elif hard:
            structure = 'hardcoded_partial'
        elif errs or (mode and '#REF!' in ''.join(forms)):
            structure = 'error'
        elif odd:
            structure = 'mixed_patterns'
        else:
            structure = 'formula'
        # direct-reference alignment
        rec['cur_ref'] = rec['cur_ref_name'] = rec['prev_ref'] = rec['prev_ref_name'] = ''
        if mode:
            refs, other = refs_in(mode, r)
            cur = [x for x in refs if CUR_FIRST <= x <= CUR_EXTRA]
            prv = [x for x in refs if PREV_FIRST <= x <= PREV_EXTRA]
            if len(set(cur)) == 1 and len(set(prv)) == 1 and not other:
                cr, pr = cur[0], prv[0]
                cn, pn = _name(cv[cr - CUR_FIRST][0]), _name(pv[pr - PREV_FIRST][0])
                rec.update(cur_ref=cr, cur_ref_name=cn or '', prev_ref=pr, prev_ref_name=pn or '')
                if not (cn == pn == label):
                    structure += '+points_at_wrong_plant'
            else:
                rec['pattern_kind'] = 'aggregate/other'
        rec['structure'] = structure
        # ---- values by name
        cr_, pr_ = cur_idx.get(label, []), prev_idx.get(label, [])
        if not label or len(cr_) != 1 or len(pr_) != 1:
            rec.update(values='no_unique_name_match' if label else 'no_label',
                       name_in_current=len(cr_), name_in_previous=len(pr_))
        else:
            crow, prow = cv[cr_[0] - CUR_FIRST], pv[pr_[0] - PREV_FIRST]
            bad, worst = [], 0.0
            for j in range(ncol):
                exp = _num(crow[off + j]) - _num(prow[off + j]) \
                    if not (is_err(crow[off + j]) or is_err(prow[off + j])) else None
                act = vcells[j]
                if exp is None or is_err(act) or isinstance(_num(act), str):
                    bad.append(COL_H + j)
                    continue
                if not values_match(act, exp):
                    bad.append(COL_H + j)
                    worst = max(worst, abs(_num(act) - exp))
            rec.update(values='match' if not bad else 'MISMATCH', value_mismatch_cols=col_ranges(bad),
                       max_abs_diff=round(worst, 6), name_in_current=1, name_in_previous=1)
        rows_out.append(rec)

    # current-block plants (data rows only) with no delta row
    cur_names = [(CUR_FIRST + i, _name(r[0])) for i, r in enumerate(cv[:CUR_EXTRA - CUR_FIRST]) if _name(r[0])]
    missing = [(rw, nm) for rw, nm in cur_names if nm not in delta_names]
    return dict(key=key, sheet=cfg['sheet'], first=first, last=last, rows=rows_out,
                current_plants_without_delta_row=missing,
                cur_name_counts={k: len(v) for k, v in cur_idx.items()},
                prev_name_counts={k: len(v) for k, v in prev_idx.items()})


# ---- reporting -------------------------------------------------------------
def summarise(res):
    rows = res['rows']
    live = [r for r in rows if r['structure'] != 'empty']
    sc = Counter(r['structure'] for r in live)
    vc = Counter(r['values'] for r in live)
    return dict(n_rows=len(live), structure=dict(sc), values=dict(vc))


def to_markdown(results, source):
    L = [f'# Delta block audit: {source}', '',
         'Read-only. "Structure" is what the formulas are; "values" is whether delta = current - previous '
         'for the plant with that name. Years are columns H (2013) to BM (2070); charts plot T (2025) onward.', '']
    for res in results:
        s = summarise(res)
        L += [f"## {res['sheet']}  (delta rows {res['first']}-{res['last']})", '',
              f"- Rows audited: {s['n_rows']}",
              f"- Structure: " + ', '.join(f'{k}: {v}' for k, v in sorted(s['structure'].items())),
              f"- Values by name: " + ', '.join(f'{k}: {v}' for k, v in sorted(s['values'].items())), '']

        def block(title, pred, fmt, limit=25):
            hits = [r for r in res['rows'] if pred(r)]
            if not hits:
                return
            L.append(f'### {title} ({len(hits)})')
            for r in hits[:limit]:
                L.append('- ' + fmt(r))
            if len(hits) > limit:
                L.append(f'- ... and {len(hits) - limit} more (see the CSV)')
            L.append('')

        block('Hard-coded cells (no formula)', lambda r: r.get('hardcoded_cols'),
              lambda r: f"row {r['delta_row']} `{r['label']}`: {r['hardcoded_cols']}")
        block('Error values / #REF!', lambda r: r.get('error_cols') or 'error' in r['structure'],
              lambda r: f"row {r['delta_row']} `{r['label']}`: {r.get('error_cols') or 'in formula text'}")
        block('Formula points at a different plant than its label',
              lambda r: 'points_at_wrong_plant' in r['structure'],
              lambda r: f"row {r['delta_row']} `{r['label']}` -> current row {r['cur_ref']} `{r['cur_ref_name']}`, "
                        f"previous row {r['prev_ref']} `{r['prev_ref_name']}`")
        block('Formulas that differ within the row', lambda r: r.get('differs_from_row_pattern'),
              lambda r: f"row {r['delta_row']} `{r['label']}`: {r['differs_from_row_pattern']}")
        block('Value mismatch: delta != current - previous (by name)', lambda r: r['values'] == 'MISMATCH',
              lambda r: f"row {r['delta_row']} `{r['label']}`: columns {r['value_mismatch_cols']}, "
                        f"max diff {r['max_abs_diff']}")
        block('Delta label matches no unique plant in current/previous',
              lambda r: r['values'] == 'no_unique_name_match',
              lambda r: f"row {r['delta_row']} `{r['label']}` (in current: {r.get('name_in_current')}, "
                        f"in previous: {r.get('name_in_previous')})")
        miss = res['current_plants_without_delta_row']
        if miss:
            L.append(f'### Current-block plants with no row in the delta block ({len(miss)})')
            L += [f'- current row {rw} `{nm}`' for rw, nm in miss[:25]]
            if len(miss) > 25:
                L.append(f'- ... and {len(miss) - 25} more')
            L.append('')
    return '\n'.join(L)


def write_outputs(results, out_dir, stem):
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    fields = ['sheet', 'delta_row', 'label', 'structure', 'values', 'hardcoded_cols', 'blank_cols', 'error_cols',
              'differs_from_row_pattern', 'value_mismatch_cols', 'max_abs_diff', 'cur_ref', 'cur_ref_name',
              'prev_ref', 'prev_ref_name', 'name_in_current', 'name_in_previous', 'pattern_kind', 'pattern']
    with open(out_dir / f'delta_audit_{stem}.csv', 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.DictWriter(f, fieldnames=fields, extrasaction='ignore')
        w.writeheader()
        for res in results:
            w.writerows(res['rows'])
    (out_dir / f'delta_audit_{stem}.md').write_text(to_markdown(results, stem), encoding='utf-8')
    (out_dir / f'delta_audit_{stem}.json').write_text(json.dumps(
        [dict(r, summary=summarise(r)) for r in results], indent=2, default=str), encoding='utf-8')
    return out_dir / f'delta_audit_{stem}.md'


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--res-db', required=True)
    ap.add_argument('--out-dir', required=True)
    ap.add_argument('--show-excel', action='store_true')
    args = ap.parse_args()
    try:
        import win32com.client as win32
    except ImportError:
        sys.exit('This script requires pywin32 (pip install pywin32) and a local Excel.')
    excel = win32.DispatchEx('Excel.Application')
    excel.Visible, excel.DisplayAlerts, excel.AskToUpdateLinks = args.show_excel, False, False
    try:
        src = Path(args.res_db)
        wb = excel.Workbooks.Open(str(src.resolve()), UpdateLinks=0, ReadOnly=True)
        try:
            wait_until_ready(excel)
            results = []
            for key, cfg in TABS.items():
                print(f"  auditing {cfg['sheet']} ...")
                ws = com_retry(lambda: wb.Sheets(cfg['sheet']))
                results.append(audit_tab(ws, key, cfg))
            md = write_outputs(results, args.out_dir, src.stem)
            for r in results:
                print(f"  {r['sheet']}: {summarise(r)}")
            print(f'  report: {md}')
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
