"""Tests for scripts/fix_delta_block.py on a synthetic sheet (no Excel)."""
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / 'scripts'), str(Path(__file__).parent)]
import audit_delta_block as ad  # noqa: E402
import fix_delta_block as fx  # noqa: E402
import snapshot_totals as st  # noqa: E402
from test_snapshot_totals import FakeApp, FakeSheet, FakeWB  # noqa: E402

CFG = st.TABS['capacity']
D0 = CFG['delta_first']
YEARS = range(st.COL_H, st.COL_BM + 1)
DIRECT = '=R[-624]C-R[-312]C'


def build():
    cur = {'A': 10.0, 'B': 20.0, 'C': 30.0, 'D': 5.0, 'TOTAL won': 65.0}
    prev = {'A': 10.0, 'B': 18.0, 'C': 30.0, 'D': 5.0, 'TOTAL won': 63.0}
    cells, forms = {}, {}
    for i, n in enumerate(cur):
        cells[(st.CUR_FIRST + i, st.COL_D)] = cells[(st.PREV_FIRST + i, st.COL_D)] = n
        for c in YEARS:
            cells[(st.CUR_FIRST + i, c)], cells[(st.PREV_FIRST + i, c)] = cur[n], prev[n]

    def put(r, label, v, f):
        if label is not None:
            cells[(r, st.COL_D)] = label
        for c in YEARS:
            cells[(r, c)] = v
            if f:
                forms[(r, c)] = f
    put(D0, 'A', 0.0, DIRECT)                                   # healthy            -> rebuild
    put(D0 + 1, 'B', 99.0, None)                                # hard-coded         -> rebuild
    put(D0 + 2, 'C', 2.0, '=R[-625]C-R[-313]C')                 # wrong plant (B)    -> rebuild (label C is unique)
    put(D0 + 3, 'STALE', 0.0, DIRECT)                          # points at D/D      -> relabel to D
    put(D0 + 4, 'C*x', 1.0, DIRECT)                             # wildcard           -> skip
    put(D0 + 5, None, 1.0, DIRECT)                              # blank label        -> skip
    put(D0 + 6, 'DUP', 1.0, DIRECT)                             # duplicate          -> skip
    put(D0 + 7, 'DUP', 1.0, DIRECT)
    put(D0 + 8, 'TOTAL won', 2.0, DIRECT)
    ws = FakeSheet(FakeApp(), cells)
    ws.formulas = forms
    return ws


@pytest.fixture
def audited():
    ws = build()
    return ws, ad.audit_tab(ws, 'capacity', CFG, scan_to=D0 + 12)


def by_row(plan):
    return {p['delta_row']: p for p in plan}


def test_plan_actions(audited):
    _, res = audited
    p = by_row(fx.plan_tab(res))
    assert p[D0]['action'] == 'rebuild'
    assert p[D0 + 1]['action'] == 'rebuild'
    assert p[D0 + 2]['action'] == 'rebuild'
    assert p[D0 + 3]['action'] == 'relabel+rebuild' and p[D0 + 3]['new_label'] == 'D'
    assert p[D0 + 4]['action'] == 'skip' and 'MATCH' in p[D0 + 4]['why']
    assert p[D0 + 5]['action'] == 'skip' and p[D0 + 5]['why'] == 'blank label'
    assert p[D0 + 6]['action'] == p[D0 + 7]['action'] == 'skip' and 'duplicate' in p[D0 + 6]['why']
    assert p[D0 + 8]['action'] == 'rebuild'


def test_relabel_never_collides_with_an_existing_label():
    ws = build()
    ws.cells[(D0 + 8 + 1, st.COL_D)] = 'D'          # not audited, but make 'D' already a delta label elsewhere
    ws.cells[(D0 + 2, st.COL_D)] = 'D'              # row C now labelled D -> 'D' used
    res = ad.audit_tab(ws, 'capacity', CFG, scan_to=D0 + 12)
    p = by_row(fx.plan_tab(res))
    assert p[D0 + 3]['action'] == 'skip'


def test_formula_text():
    assert fx.delta_formula(650) == (
        '=N(INDEX(H$11:H$316,MATCH($D650,$D$11:$D$316,0)))-N(INDEX(H$323:H$628,MATCH($D650,$D$323:$D$628,0)))')


def test_apply_writes_only_planned_rows_and_logs(audited):
    ws, res = audited
    plan = fx.plan_tab(res)
    log = []
    fx.apply_tab(ws, CFG, plan, log)
    rows_written = {w[0] for w in ws.written}
    assert rows_written == {D0, D0 + 1, D0 + 2, D0 + 3, D0 + 8}
    for r0, c1, r2, c2, f in ws.written:
        assert (c1, c2) == (st.COL_H, st.COL_BM) and r0 == r2 and f == fx.delta_formula(r0)
    assert ws.cells[(D0 + 3, st.COL_D)] == 'D'                         # relabelled
    assert ['TOTAL-PLANT CAPACITIES', f'D{D0 + 3}', 'STALE', 'D'] in log
    assert len([x for x in log if x[1].startswith('H') or x[1][0] in 'IJK']) > 0


def test_live_test_detects_a_dead_formula_and_restores_cell():
    ws = build()
    wb = FakeWB({CFG['sheet']: ws.cells})
    wb._s[CFG['sheet']].formulas = ws.formulas
    sheet = wb.Sheets(CFG['sheet'])
    plan = [dict(sheet=CFG['sheet'], delta_row=D0 + 1, label='B', new_label='', action='rebuild', why='', was='')]
    col = st.COL_H + 20
    before = sheet.cells[(st.PREV_FIRST + 1, col)]

    # a LIVE formula: the app's recalculation recomputes the delta from current - previous
    def recalc(app=wb.Application):
        sheet.cells[(D0 + 1, col)] = sheet.cells[(st.CUR_FIRST + 1, col)] - sheet.cells[(st.PREV_FIRST + 1, col)]
    wb.Application.CalculateFull = recalc
    fx.live_test(wb, 'capacity', CFG, plan, wb.Application, log=lambda *_: None)
    assert sheet.cells[(st.PREV_FIRST + 1, col)] == before

    # a DEAD (hard-coded) cell does not move -> must raise
    wb.Application.CalculateFull = lambda: None
    with pytest.raises(SystemExit, match='LIVE TEST FAILED'):
        fx.live_test(wb, 'capacity', CFG, plan, wb.Application, log=lambda *_: None)
    assert sheet.cells[(st.PREV_FIRST + 1, col)] == before
