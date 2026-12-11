"""Tests for scripts/audit_delta_block.py on a small synthetic sheet with one
planted fault of each kind (no Excel, no workbook needed)."""
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / 'scripts'), str(Path(__file__).parent)]
import audit_delta_block as ad  # noqa: E402
import snapshot_totals as st  # noqa: E402
from test_snapshot_totals import FakeApp, FakeSheet  # noqa: E402

CFG = st.TABS['capacity']
D0 = CFG['delta_first']            # 635
YEARS = range(st.COL_H, st.COL_BM + 1)
DIRECT = '=R[-624]C-R[-312]C'


def build():
    cur = {'A': 10.0, 'B': 20.0, 'C': 30.0, 'D': 5.0, 'TOTAL won': 65.0}
    prev = {'A': 10.0, 'B': 18.0, 'C': 30.0, 'D': 5.0, 'TOTAL won': 63.0}
    cells, forms = {}, {}
    for i, n in enumerate(cur):
        cells[(st.CUR_FIRST + i, st.COL_D)] = n
        cells[(st.PREV_FIRST + i, st.COL_D)] = n
        for c in YEARS:
            cells[(st.CUR_FIRST + i, c)] = cur[n]
            cells[(st.PREV_FIRST + i, c)] = prev[n]
    def put(r, label, value_fn, formula_fn):
        cells[(r, st.COL_D)] = label
        for c in YEARS:
            cells[(r, c)] = value_fn(c)
            f = formula_fn(c)
            if f is not None:
                forms[(r, c)] = f
    put(D0, 'A', lambda c: 0.0, lambda c: DIRECT)                                        # healthy
    put(D0 + 1, 'B', lambda c: 99.0 if c < 20 else 2.0,                                  # H:S hard-coded
        lambda c: None if c < 20 else DIRECT)
    put(D0 + 2, 'C', lambda c: 2.0, lambda c: '=R[-625]C-R[-313]C')                      # points at plant B
    put(D0 + 3, 'TOTAL won', lambda c: 2.0, lambda c: '=SUM(R[-3]C:R[-1]C)')              # aggregate, right value
    ws = FakeSheet(FakeApp(), cells)
    ws.formulas = forms
    return ws


@pytest.fixture(scope='module')
def result():
    return ad.audit_tab(build(), 'capacity', CFG, scan_to=D0 + 10)


def row(result, label):
    return next(r for r in result['rows'] if r['label'] == label)


def test_healthy_row_is_clean(result):
    r = row(result, 'A')
    assert r['structure'] == 'formula' and r['values'] == 'match'


def test_hardcoded_columns_found_and_value_mismatch(result):
    r = row(result, 'B')
    assert r['structure'] == 'hardcoded_partial' and r['hardcoded_cols'] == 'H:S'
    assert r['values'] == 'MISMATCH' and r['value_mismatch_cols'] == 'H:S' and r['max_abs_diff'] == 97.0


def test_formula_pointing_at_wrong_plant(result):
    r = row(result, 'C')
    assert 'points_at_wrong_plant' in r['structure']
    assert (r['cur_ref_name'], r['prev_ref_name']) == ('B', 'B')
    assert r['values'] == 'MISMATCH'          # 2 reported, 0 expected for plant C


def test_aggregate_row_validated_by_value(result):
    r = row(result, 'TOTAL won')
    assert r['structure'] == 'formula' and r.get('pattern_kind') == 'aggregate/other'
    assert r['values'] == 'match'


def test_plant_without_delta_row_listed(result):
    assert result['current_plants_without_delta_row'] == [(st.CUR_FIRST + 3, 'D')]


def test_audit_stops_at_total_won(result):
    assert result['last'] == D0 + 3


def test_markdown_mentions_each_fault(result):
    md = ad.to_markdown([result], 'x')
    for needle in ('Hard-coded cells', 'H:S', 'different plant', 'no row in the delta block', '`D`'):
        assert needle in md


def test_helpers():
    assert ad.col_ranges([8, 9, 10, 12]) == 'H:J, L'
    assert ad.refs_in('=R[-624]C-R[-312]C', 635) == ([11, 323], False)
    assert ad.refs_in("='OUTPUT-RO'!R[1]C+R5C", 10) == ([5], True)
    assert ad.values_match(None, 0.0) and ad.values_match(1.0, 1.0 + 1e-12) and not ad.values_match(1.0, 1.1)
