"""Tests for scripts/snapshot_totals.py using a minimal fake of the Excel COM
object model, loaded with the REAL cached values of the reference workbook.

No Excel needed (so it runs anywhere), but it exercises the real layout and the
real plant lists. It cannot prove Excel's Copy/PasteSpecial behaves identically;
that part needs one live run on the Windows machine (see SKILL.md).

Run:  python -m pytest res-db-update/tests -q      (needs: pip install pyxlsb pytest)
"""
import csv
import json
import sys
import tempfile
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
import snapshot_totals as st  # noqa: E402

XLSB = next((ROOT / 'references').glob('RES Database Central-*.xlsb'), None)
pytestmark = pytest.mark.skipif(XLSB is None, reason='reference workbook not present')


# ---- fake COM ---------------------------------------------------------------
class FakeRange:
    def __init__(self, ws, r1, c1, r2, c2):
        self.ws, self.r1, self.c1, self.r2, self.c2 = ws, r1, c1, r2, c2

    @property
    def Value2(self):
        g = tuple(tuple(self.ws.cells.get((r, c)) for c in range(self.c1, self.c2 + 1))
                  for r in range(self.r1, self.r2 + 1))
        return g[0][0] if len(g) == 1 and len(g[0]) == 1 else g

    @Value2.setter
    def Value2(self, v):
        self.ws.cells[(self.r1, self.c1)] = v

    @property
    def FormulaR1C1(self):
        g = tuple(tuple(self.ws.formulas.get((r, c), self.ws.cells.get((r, c)))
                        for c in range(self.c1, self.c2 + 1)) for r in range(self.r1, self.r2 + 1))
        return g[0][0] if len(g) == 1 and len(g[0]) == 1 else g

    @property
    def Formula(self):
        return self.FormulaR1C1

    @Formula.setter
    def Formula(self, v):
        self.ws.written.append((self.r1, self.c1, self.r2, self.c2, v))

    def ClearContents(self):
        self.ws.cleared.append((self.r1, self.c1, self.r2, self.c2))

    def Copy(self):
        self.ws.app.clip = self

    def PasteSpecial(self, paste):
        assert paste == st.XL_PASTE_VALUES
        s = self.ws.app.clip
        assert (s.r2 - s.r1, s.c2 - s.c1) == (self.r2 - self.r1, self.c2 - self.c1), 'shape mismatch'
        for i in range(s.r2 - s.r1 + 1):
            for j in range(s.c2 - s.c1 + 1):
                self.ws.cells[(self.r1 + i, self.c1 + j)] = s.ws.cells.get((s.r1 + i, s.c1 + j))


class FakeSheet:
    def __init__(self, app, cells):
        self.app, self.cells, self.formulas, self.written, self.cleared = app, cells, {}, [], []

    def Cells(self, r, c):
        return FakeRange(self, r, c, r, c)

    def Range(self, a, b):
        return FakeRange(self, a.r1, a.c1, b.r2, b.c2)

    @property
    def Application(self):
        return self.app


class FakeApp:
    def __init__(self):
        self.Calculation, self.CutCopyMode, self.clip, self.calcs = -4105, False, None, 0

    def CalculateFull(self):
        self.calcs += 1


class FakeWB:
    def __init__(self, sheets):
        self.Application = FakeApp()
        self._s = {n: FakeSheet(self.Application, c) for n, c in sheets.items()}

    def Sheets(self, name):
        return self._s[name]


def _load():
    from pyxlsb import open_workbook
    out = {}
    with open_workbook(str(XLSB)) as wb:
        for cfg in st.TABS.values():
            cells = {}
            with wb.get_sheet(cfg['sheet']) as sh:
                for row in sh.rows(sparse=True):
                    for c in row:
                        if c.v is not None:
                            cells[(c.r + 1, c.c + 1)] = c.v
            out[cfg['sheet']] = cells
    return out


@pytest.fixture(scope='module')
def real_cells():
    return _load()


@pytest.fixture
def wb(real_cells):
    return FakeWB({k: dict(v) for k, v in real_cells.items()})


def cur_prev(ws):
    """(current, previous) values for rows 11..315 cols D..BM / 323..627."""
    g = lambda r0: [[ws.cells.get((r0 + i, c)) for c in range(st.COL_D, st.COL_BM + 1)]
                    for i in range(st.CUR_TOTAL - st.CUR_FIRST + 1)]
    return g(st.CUR_FIRST), g(st.PREV_FIRST)


# ---- tests ------------------------------------------------------------------
def test_real_workbook_passes_anchor_checks(wb):
    for cfg in st.TABS.values():
        st.check_anchors(wb.Sheets(cfg['sheet']), cfg)


def test_copy_makes_previous_equal_current_and_stamps_label(wb):
    with tempfile.TemporaryDirectory() as d:
        s = st.snapshot(wb, 'RES Database Central-8z-Q4_2026.xlsb', snapshot_dir=d, log=lambda *_: None)
    for key, cfg in st.TABS.items():
        ws = wb.Sheets(cfg['sheet'])
        cur, prev = cur_prev(ws)
        for i, (a, b) in enumerate(zip(cur, prev)):
            for j, (x, y) in enumerate(zip(a, b)):
                if j == 1:          # col E 'Plant Mask' is deliberately not copied
                    continue
                assert st._same(x, y), (key, st.CUR_FIRST + i, st.col_letter(st.COL_D + j), x, y)
        # expired-subsidies row
        for c in range(st.COL_H, st.COL_BM + 1):
            assert st._same(ws.cells.get((st.CUR_EXTRA, c)), ws.cells.get((st.PREV_EXTRA, c)))
        assert ws.cells[(st.LABEL_ROW, st.LABEL_COL)].startswith('Updated: ')
        assert s['tabs'][key]['old_label'] == 'Updated: 18/02/2026 (to Q1 2026 final)'
    assert wb.Sheets('TOTAL-PLANT GENERATION').cells[(st.LABEL_ROW, st.LABEL_COL)].endswith('(to Q4 2026 final)')
    # generation's col B mirrors D (the sheet's own =IF(B=D,0,1) check)
    gws = wb.Sheets('TOTAL-PLANT GENERATION')
    assert all(st._same(gws.cells.get((r, 2)), gws.cells.get((r, 4)))
               for r in range(st.PREV_FIRST, st.PREV_TOTAL + 1))


def test_label_and_calc_mode_restored(wb):
    st.snapshot(wb, 'x Q4_2026.xlsb', label='Updated: 01/01/2027 (to Q4 2026 final)', log=lambda *_: None)
    assert wb.Application.Calculation == -4105 and wb.Application.calcs == 1
    assert wb.Sheets('TOTAL-PLANT CAPACITIES').cells[(318, 5)] == 'Updated: 01/01/2027 (to Q4 2026 final)'


def test_sidecar_is_keyed_by_plant_and_has_years(wb):
    with tempfile.TemporaryDirectory() as d:
        st.snapshot(wb, 'RES Database Central-8z-Q4_2026.xlsb', snapshot_dir=d, log=lambda *_: None)
        rows = list(csv.DictReader(open(Path(d) / 'RES Database Central-8z-Q4_2026__snapshot_capacity.csv',
                                        encoding='utf-8-sig')))
        meta = json.load(open(Path(d) / 'RES Database Central-8z-Q4_2026__snapshot_meta.json'))
    assert rows[0]['plant'] == 'sol_roc_mid_z3' and rows[1]['plant'] == 'sol_roc_mid_z4'
    assert '2013' in rows[0] and '2064' in rows[0]
    assert abs(float(rows[1]['2013']) - 4.272010989) < 1e-6          # same value as cached H12
    assert any(r['plant'] == 'TOTAL won' for r in rows)
    assert meta['label'].startswith('Updated: ') and not meta['dry_run']


def test_dry_run_writes_no_cells(wb, real_cells):
    st.snapshot(wb, 'RES Database Central-8z-Q4_2026.xlsb', dry_run=True, log=lambda *_: None)
    for k, v in real_cells.items():
        assert wb._s[k].cells == v


def test_moved_layout_aborts_with_no_writes(wb, real_cells):
    ws = wb.Sheets('TOTAL-PLANT GENERATION')
    ws.cells[(st.CUR_TOTAL, st.COL_D)] = 'something else'
    with pytest.raises(st.SnapshotError, match='not what the snapshot expects'):
        st.snapshot(wb, 'RES Database Central-8z-Q4_2026.xlsb', log=lambda *_: None)
    assert wb.Sheets('TOTAL-PLANT CAPACITIES').cells == real_cells['TOTAL-PLANT CAPACITIES']


def test_error_in_current_block_aborts_before_any_write(wb, real_cells):
    wb.Sheets('TOTAL-PLANT GENERATION').cells[(40, 10)] = -2146826265    # #REF!
    with pytest.raises(st.SnapshotError, match=r'#REF!'):
        st.snapshot(wb, 'RES Database Central-8z-Q4_2026.xlsb', log=lambda *_: None)
    assert wb.Sheets('TOTAL-PLANT CAPACITIES').cells == real_cells['TOTAL-PLANT CAPACITIES']  # tab 1 untouched too
    assert wb.Application.Calculation == -4105


def test_refuses_already_updated_workbook(wb):
    with pytest.raises(st.SnapshotError, match='already-updated'):
        st.snapshot(wb, 'RES Database Central-8z-Q4_2026 - updated.xlsb', log=lambda *_: None)


def test_verification_catches_a_bad_paste(wb, monkeypatch):
    real = st._paste_values

    def flaky(src, dst):
        real(src, dst)
        if dst.r1 == st.PREV_FIRST and dst.c1 == st.COL_F:
            dst.ws.cells[(st.PREV_FIRST + 5, st.COL_H + 3)] = 12345.0
    monkeypatch.setattr(st, '_paste_values', flaky)
    with pytest.raises(st.SnapshotError, match='Verification FAILED'):
        st.snapshot(wb, 'RES Database Central-8z-Q4_2026.xlsb', log=lambda *_: None)


def test_cycle_tag_and_default_label():
    assert st.cycle_tag('RES Database Central-8z-Q4_2026.xlsb') == 'Q4 2026'
    assert st.cycle_tag('nothing.xlsb') is None
    with pytest.raises(st.SnapshotError):
        st.default_label('nothing.xlsb')


def test_com_retry_waits_out_a_busy_excel(monkeypatch):
    monkeypatch.setattr(st.time, 'sleep', lambda *_: None)
    calls = {'n': 0}

    class Busy(Exception):
        pass

    def flaky():
        calls['n'] += 1
        if calls['n'] < 3:
            raise Busy(st.RPC_REJECTED, 'Call was rejected by callee.')
        return 'ok'

    assert st.com_retry(flaky) == 'ok' and calls['n'] == 3
    with pytest.raises(ValueError):                       # other errors are not swallowed
        st.com_retry(lambda: (_ for _ in ()).throw(ValueError('boom')))
