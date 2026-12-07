"""Tracing precedents and dependents (model/audit.py) and the trace list (quickfix) UI."""
import pytest

from termse.model import audit, names, structure, tables
from termse.model.audit import DEPENDENTS, PRECEDENTS, Trace
from termse.model.refs import Rect, parse_addr, parse_range
from termse.ui.app import TermSEApp
from tests.test_ui import _ready, type_text


def _trace(ws, kind, a1, sheet=None):
    return Trace(ws.book, kind, sheet or ws.sheet, parse_range(a1))


def _labels(t, level=None):
    return [e.label(t.sheet) for e in t.entries if level is None or e.level == level]


@pytest.fixture
def chain(ws):
    """A1, A2 constants; A3 = A1+A2; B1 = SUM(A1:A3)+C1; C1 constant; D1 = B1*2."""
    ws["A1"] = 1
    ws["A2"] = 2
    ws["A3"] = "=A1+A2"
    ws["B1"] = "=SUM(A1:A3)+C1"
    ws["C1"] = 5
    ws["D1"] = "=B1*2"
    return ws


# --------------------------------------------------------------------------- precedents


def test_direct_precedents_then_next_level(chain):
    t = _trace(chain, PRECEDENTS, "B1")
    assert t.extend() == 2
    assert _labels(t) == ["A1:A3", "C1"]
    # level 2: the formula inside A1:A3 (A3) refers to A1 and A2
    assert t.extend() == 2
    assert _labels(t, 2) == ["A1", "A2"]
    assert [e.level for e in t.entries] == [1, 1, 2, 2]
    assert t.extend() == 0  # nothing left
    assert len(t.levels) == 2


def test_extend_all_matches_repeated_extend(chain):
    a = _trace(chain, PRECEDENTS, "D1")
    a.extend_all()
    b = _trace(chain, PRECEDENTS, "D1")
    while b.extend():
        pass
    assert a.entries == b.entries
    assert _labels(a) == ["B1", "A1:A3", "C1", "A1", "A2"]


def test_constant_has_no_precedent_formulas(chain):
    t = _trace(chain, PRECEDENTS, "C1")
    assert t.origin_keys == []
    assert t.extend() == 0


def test_precedents_of_a_selection_are_merged(chain):
    t = _trace(chain, PRECEDENTS, "A3:B1")  # A3 and B1 (and A1:A2, B2:B3 which are not formulas)
    t.extend()
    assert _labels(t) == ["A1", "A1:A3", "C1", "A2"]


def test_precedents_across_sheets_through_names_and_tables(ws):
    b = ws.book
    other = structure.add_sheet(b, "Data", record=False)
    b.set_input(other, 2, 2, "7")
    b.set_input(other, 1, 1, "=1+1")
    names.set_name(b, "Rate", "=Data!$B$2", None, ws.sheet)
    for r, row in enumerate([["Item", "Qty"], ["a", 2], ["b", 3]], 1):
        for c, x in enumerate(row, 1):
            b.set_input(ws.sheet, r, c, str(x))
    tables.create(b, ws.sheet, Rect(1, 1, 3, 2))
    ws["E1"] = "=SUM(Table1[Qty])*Rate+Data!A1"
    t = _trace(ws, PRECEDENTS, "E1")
    t.extend()
    assert set(_labels(t)) == {"B2:B3", "Data!B2", "Data!A1"}
    # entries on the trace's own sheet come first
    assert _labels(t)[0] == "B2:B3"
    assert t.extend() == 0  # Data!A1's formula has no references


def test_cycle_stops(ws):
    ws["A1"] = "=B1"
    ws["B1"] = "=A1"
    t = _trace(ws, PRECEDENTS, "A1")
    assert t.extend_all() == 2
    assert _labels(t) == ["B1", "A1"]  # the loop back to the origin shows the cycle


def test_spill_anchor_found_through_spilled_cell(ws):
    ws["A1"] = 3
    ws["B1"] = "=SEQUENCE(A1)"
    ws["C1"] = "=SUM(B2:B3)"  # only spilled cells, not the anchor
    t = _trace(ws, PRECEDENTS, "C1")
    t.extend_all()
    assert _labels(t) == ["B2:B3", "A1"]


def test_indirect_is_noted(ws):
    ws["A1"] = "B1"
    ws["C1"] = '=INDIRECT(A1)'
    t = _trace(ws, PRECEDENTS, "C1")
    t.extend()
    assert _labels(t) == ["A1"]
    assert any("INDIRECT" in n and "C1" in n for n in t.notes)


# --------------------------------------------------------------------------- dependents


def test_dependents_levels(chain):
    t = _trace(chain, DEPENDENTS, "A1")
    assert t.extend() == 2
    assert _labels(t) == ["B1", "A3"]
    assert t.extend() == 1
    assert _labels(t, 2) == ["D1"]  # B1 (via A3) isn't listed twice
    assert t.extend() == 0


def test_dependents_of_a_range(chain):
    t = _trace(chain, DEPENDENTS, "C1:C5")
    t.extend_all()
    assert _labels(t) == ["B1", "D1"]


def test_dependents_on_other_sheets(ws):
    b = ws.book
    other = structure.add_sheet(b, "Calc", record=False)
    ws["A1"] = 4
    b.set_input(other, 3, 1, f"={ws.sheet.name}!A1*2")
    t = _trace(ws, DEPENDENTS, "A1")
    t.extend()
    assert _labels(t) == ["Calc!A3"]


def test_same_origin(chain):
    t = _trace(chain, PRECEDENTS, "B1")
    assert t.same_origin(PRECEDENTS, chain.sheet, parse_range("B1"))
    assert not t.same_origin(DEPENDENTS, chain.sheet, parse_range("B1"))
    assert not t.same_origin(PRECEDENTS, chain.sheet, parse_range("B2"))


def test_entry_cap(ws, monkeypatch):
    monkeypatch.setattr(audit, "MAX_ENTRIES", 3)
    ws["A1"] = 1
    for r in range(1, 6):
        ws[f"B{r}"] = "=A1"
    t = _trace(ws, DEPENDENTS, "A1")
    assert t.extend() == 3
    assert t.capped and any("stopped" in n for n in t.notes)
    assert t.extend() == 0


# --------------------------------------------------------------------------- UI


def _fill(app, cells, sheet=None):
    b = app.book
    s = sheet or app.grid.sheet
    for a1, text in cells.items():
        b.set_input(s, *parse_addr(a1), str(text))
    app.after_change()


CHAIN = {"A1": 1, "A2": 2, "A3": "=A1+A2", "B1": "=SUM(A1:A3)+C1", "C1": 5, "D1": "=B1*2"}


def _bg(app, a1):
    """Background color of a cell's content as rendered."""
    g = app.grid
    r, c = parse_addr(a1)
    L = g.layout()
    y = L.co_h + 1 + L.rows.index(r)
    strip = g.render_line(y)
    x = next(x for cc, x, w in L.cols if cc == c)
    pos = 0
    for seg in strip:
        if pos <= x < pos + len(seg.text) and seg.style is not None:
            return seg.style.bgcolor.name
        pos += len(seg.text)
    raise AssertionError("cell not found")


@pytest.mark.asyncio
async def test_trace_twice_adds_a_level_in_a_new_color():
    app = TermSEApp()
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        _fill(app, CHAIN)
        app.grid.set_cursor(1, 2)  # B1
        plain = _bg(app, "A2")
        await pilot.press("alt+p")
        t = app.tracing
        assert t is not None and len(t.levels) == 1
        assert "Precedents of B1" in app.message
        lvl1 = _bg(app, "A2")  # inside A1:A3
        assert lvl1 != plain
        assert _bg(app, "E5") == plain
        await pilot.press("alt+p")
        assert len(app.tracing.levels) == 2 and app.tracing is t
        lvl2 = _bg(app, "A2")  # A2 is now also a level-2 cell entry: drawn in level 2's color
        assert lvl2 not in (plain, lvl1)
        await pilot.press("alt+p")
        assert "No more precedents" in app.message
        await pilot.press("escape")
        assert app.tracing is None and app.grid.audit is None
        assert _bg(app, "A2") == plain


@pytest.mark.asyncio
async def test_f8_steps_through_entries_across_sheets():
    app = TermSEApp()
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        b = app.book
        other = structure.add_sheet(b, "Data", record=False)
        _fill(app, {"A1": 3, "B1": "=A1+Data!C4"})
        b.set_input(other, 4, 3, "9")
        app.grid.set_cursor(1, 2)
        await pilot.press("alt+p")
        await pilot.press("f8")
        assert app.grid.sheet is b.sheets[0] and app.grid.active == (1, 1)
        assert "Precedent 1 of 2" in app.message
        await pilot.press("f8")
        assert app.grid.sheet is other and app.grid.active == (4, 3)
        await pilot.press("f8")
        assert "last" in app.message and app.grid.active == (4, 3)
        await pilot.press("shift+f8")
        assert app.grid.sheet is b.sheets[0] and app.grid.active == (1, 1)


@pytest.mark.asyncio
async def test_trace_list_pane():
    app = TermSEApp()
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        _fill(app, CHAIN)
        app.grid.set_cursor(1, 1)  # A1
        await pilot.press("alt+d")
        assert [e.rect.a1() for e in app.tracing.entries] == ["B1", "A3"]
        assert not app.qf.shown
        await pilot.press("alt+q")
        await pilot.pause(0.05)
        assert app.qf.shown and app.qf.options.has_focus
        assert app.qf.options.option_count == 2
        await pilot.press("alt+d")  # works from the list too: same origin, so level 2 (D1) is added
        await pilot.pause(0.05)
        assert app.qf.options.option_count == 3
        await pilot.press("j", "enter")
        await pilot.pause(0.05)
        assert app.grid.has_focus and app.grid.active == (3, 1)
        assert app.qf.shown  # the list stays open, as in vim
        await pilot.press("alt+q")  # focus the list again
        await pilot.press("q")
        await pilot.pause(0.05)
        assert not app.qf.shown and app.grid.has_focus
        assert app.tracing is not None  # closing the list keeps the trace


@pytest.mark.asyncio
async def test_no_formula_message():
    app = TermSEApp()
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        _fill(app, CHAIN)
        app.grid.set_cursor(1, 3)  # C1: a constant
        await pilot.press("alt+p")
        assert app.tracing is None and "C1 has no formula" in app.message
        await pilot.press("f8")
        assert "No trace" in app.message


@pytest.mark.asyncio
async def test_vi_quickfix_keys_and_commands():
    app = TermSEApp(vi=True)
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        _fill(app, CHAIN)
        app.grid.set_cursor(1, 4)  # D1
        await pilot.press("g", "d")
        assert [e.rect.a1() for e in app.tracing.entries] == ["B1"]
        await pilot.press("g", "d")
        assert [e.rect.a1() for e in app.tracing.entries] == ["B1", "A1:A3", "C1"]
        await pilot.press("right_square_bracket", "q")
        assert app.grid.active == (1, 2)
        await pilot.press("2", "right_square_bracket", "q")
        assert app.grid.active == (1, 3)  # C1
        await pilot.press("left_square_bracket", "q")
        assert app.grid.selection == Rect(1, 1, 3, 1)  # A1:A3 selected
        app.vi.ex("cc 1")
        assert app.grid.active == (1, 2)
        app.vi.ex("cla")
        assert app.grid.active == (1, 3)
        app.vi.ex("cfirst")
        assert app.grid.active == (1, 2)
        app.vi.ex("copen")
        await pilot.pause(0.05)
        assert app.qf.shown
        app.vi.ex("ccl")
        await pilot.pause(0.05)
        assert not app.qf.shown
        app.vi.ex("noh")
        assert app.tracing is None
        # gD traces every level at once; :dep! too
        app.grid.set_cursor(1, 4)
        await pilot.press("g", "D")
        assert len(app.tracing.levels) == 3
        app.grid.set_cursor(1, 1)
        app.vi.ex("dep!")
        assert [e.rect.a1() for e in app.tracing.entries] == ["B1", "A3", "D1"]
        await pilot.press("escape")
        assert app.tracing is None
        await type_text(pilot, ":prec")
        await pilot.press("enter")
        assert "A1 has no formula" in app.message
