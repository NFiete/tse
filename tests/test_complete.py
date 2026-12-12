"""Formula autocomplete and argument hints (formula/complete.py, formula/signatures.py, ui/completion.py)."""
import pytest

from termse.formula.complete import candidates, context
from termse.formula.registry import FUNCTIONS
from termse.formula.signatures import SIGNATURES
from termse.io import xlsx
from termse.model import names, tables
from termse.model.refs import Rect
from termse.ui.app import TermSEApp
from termse.ui.completion import hint_text

from tests.test_ui import _ready, type_text

INTERNAL = {"_TRO_ALL", "_TRO_LEADING", "_TRO_TRAILING", "ANCHORARRAY", "SINGLE"}


def test_every_function_has_a_signature():
    assert sorted(set(FUNCTIONS) - set(SIGNATURES) - INTERNAL) == []
    assert sorted(set(SIGNATURES) - set(FUNCTIONS)) == []


@pytest.mark.parametrize("name", sorted(SIGNATURES))
def test_signature_matches_argument_counts(name):
    sig, spec = SIGNATURES[name], FUNCTIONS[name]
    assert sig.max_args == spec.max_args
    if spec.kind == "scalar":
        assert sig.required == spec.min_args
    else:  # raw/lazy functions may check their own minimum
        assert sig.required >= spec.min_args
    assert sig.desc


def test_param_index_with_repeating_groups():
    sumifs = SIGNATURES["SUMIFS"]
    assert [sumifs.param_index(i) for i in range(8)] == [0, 1, 2, 3, 4, 3, 4, 3]
    assert [SIGNATURES["SUM"].param_index(i) for i in range(4)] == [0, 1, 1, 1]
    assert [SIGNATURES["CHOOSE"].param_index(i) for i in range(4)] == [0, 1, 2, 2]
    assert [SIGNATURES["IFS"].param_index(i) for i in range(5)] == [0, 1, 2, 3, 2]
    assert SIGNATURES["VLOOKUP"].param_index(3) == 3
    assert SIGNATURES["VLOOKUP"].param_index(4) is None
    assert SIGNATURES["LAMBDA"].parts() == ["[parameter1]", "...", "calculation"]


def test_hint_text_highlights_the_current_argument():
    t = hint_text(SIGNATURES["VLOOKUP"], 1)
    assert t.plain == "VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])"
    bold = [t.plain[s.start:s.end] for s in t.spans if "bold" in str(s.style)]
    assert bold == ["table_array"]
    # too wide: cut down, keeping the current argument in view
    t = hint_text(SIGNATURES["PIVOTBY"], 9, width=40)
    assert t.cell_len <= 40 and "filter_array" in t.plain and t.plain.startswith("…")


@pytest.mark.parametrize("text,prefix,call", [
    ("=VLO", "VLO", None),
    ("=(1+2)*su", "su", None),
    ("=SUM(A1,VLOOKUP(B2,C:D,", "", ("VLOOKUP", 2)),
    ("=SUM(A1,VLOOKUP(B2,C:D,1),", "", ("SUM", 2)),
    ('=IF("a,b",', "", ("IF", 1)),  # comma in a string
    ("=SUM({1,2,3},", "", ("SUM", 1)),  # commas in an array constant
    ("=SUM('My, Sheet'!A1,", "", ("SUM", 1)),
    ("=SUM(Table1[[#This Row],[a]],", "", ("SUM", 1)),
    ("=SUM((1,2),", "", ("SUM", 1)),  # a grouping parenthesis isn't a call
    ("=_xlfn.XLOOKUP(1,", "", ("XLOOKUP", 1)),
    ("=IF(A1,co", "co", ("IF", 1)),
    ("=A1:B", "", None),  # part of a reference
    ("=Sheet1!Ra", "", None),
    ('="ab', "", None),  # in a string
    ("=1E", "", None),
    ("=LOG1", "LOG1", None),  # looks like a cell, but LOG10 starts with it
    ("=Table1[", "", None),
])
def test_context(text, prefix, call):
    ctx = context(text, len(text))
    assert ctx.prefix == prefix
    assert (ctx.call.name, ctx.call.arg) == call if call else ctx.call is None


def test_context_in_the_middle_of_a_formula():
    text = "=SUM(A1,B2)+MAX(C1)"
    ctx = context(text, text.index("B2"))
    assert (ctx.call.name, ctx.call.arg) == ("SUM", 1)
    # cursor inside a word that continues: no completion
    assert context("=VLOOKUP(1", 3).prefix == ""


def test_candidates_include_names_and_tables():
    book = xlsx.new_workbook()
    s = book.sheets[0]
    with book.transaction("put", None):
        for r, row in enumerate([["Item", "Qty"], ["a", 1]], 1):
            for c, x in enumerate(row, 1):
                book.set_raw(s, r, c, x)
    names.set_name(book, "Rate", "$A$1", None, s)
    names.set_name(book, "RowTotal", "=LAMBDA(x,x*2)", None, s)
    tables.create(book, s, Rect(1, 1, 2, 2))
    tname = tables.tables_of(book)[0].name
    got = {c.name: (c.kind, c.insert) for c in candidates(book, s, "r")}
    assert got["Rate"] == ("name", "Rate")
    assert got["RowTotal"] == ("name", "RowTotal(")  # a LAMBDA name is called like a function
    assert got["ROUND"] == ("function", "ROUND(")
    assert {c.name: c.kind for c in candidates(book, s, tname[:3])}[tname] == "table"
    assert [c.insert for c in candidates(None, None, "tru")] == ["TRUE", "TRUNC("]
    exact = candidates(None, None, "sum")
    assert exact[0].name == "SUM"


@pytest.mark.asyncio
async def test_autocomplete_and_hints():
    app = TermSEApp()
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        pop = app.popup
        await type_text(pilot, "=VLO")
        await pilot.pause()
        assert pop.listing and [c.name for c in pop.items] == ["VLOOKUP"]
        await pilot.press("tab")
        assert app.formula.value == "=VLOOKUP("
        assert app.editing is not None
        await pilot.pause()
        assert pop.mode == "hint" and "lookup_value" in str(pop.render())
        await type_text(pilot, "A1,")
        await pilot.pause()
        assert pop.mode == "hint"
        # Down / Ctrl+N move in the list, Tab inserts
        await type_text(pilot, "su")
        await pilot.pause()
        names_shown = [c.name for c in pop.items]
        assert names_shown[:3] == ["SUBSTITUTE", "SUBTOTAL", "SUM"]
        await pilot.press("down", "ctrl+n", "ctrl+p", "down", "tab")
        assert app.formula.value == "=VLOOKUP(A1,SUM("
        # Esc closes the list and keeps editing
        await type_text(pilot, "co")
        await pilot.pause()
        assert pop.listing
        await pilot.press("escape")
        await pilot.pause()
        assert app.editing is not None and not pop.listing
        assert pop.mode == "hint"  # back to SUM's arguments
        await type_text(pilot, "u")  # still the same word: the list stays closed
        await pilot.pause()
        assert not pop.listing
        # with no list open, Esc cancels the edit as usual, and Enter commits
        await pilot.press("escape")
        assert app.editing is None and not pop.display
        await type_text(pilot, "=1+2")
        await pilot.press("enter")
        assert app.editing is None and not pop.display
        assert app.book.get_value(app.book.sheets[0], 1, 1) == 3


@pytest.mark.asyncio
async def test_tab_and_arrows_unchanged_without_a_list():
    app = TermSEApp()
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        await type_text(pilot, "=SUM(")
        await pilot.press("down", "shift+down")  # point mode still works under the hint
        assert app.formula.value == "=SUM(A2:A3"
        assert app.popup.mode == "hint"
        await pilot.press("tab")
        assert app.editing is None and app.grid.active == (1, 2)
        assert not app.popup.display
        await type_text(pilot, "=PI(")
        await pilot.press("right")  # pointing, not the list
        assert app.formula.value == "=PI(C1"


@pytest.mark.asyncio
async def test_accepting_before_an_existing_parenthesis():
    app = TermSEApp()
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        await type_text(pilot, "=SUM(1)")
        await pilot.press("f2", "home", "right", "delete", "delete", "delete")  # "=(1)", retyping the name
        await type_text(pilot, "aver")
        await pilot.pause()
        assert app.popup.listing
        await pilot.press("tab")
        assert app.formula.value == "=AVERAGE(1)"  # no second "("
        assert app.formula.cursor_position == len("=AVERAGE(")


@pytest.mark.asyncio
async def test_click_a_completion():
    app = TermSEApp()
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        await type_text(pilot, "=1+su")
        await pilot.pause()
        await pilot.click("#completion", offset=(2, 2))
        await pilot.pause()
        assert app.formula.value == "=1+SUM("
        assert app.focused is app.formula


@pytest.mark.asyncio
async def test_vi_completion_keys():
    app = TermSEApp(vi=True)
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        await type_text(pilot, "=")
        await type_text(pilot, "rou")
        await pilot.pause()
        assert [c.name for c in app.popup.items] == ["ROUND", "ROUNDDOWN", "ROUNDUP"]
        await pilot.press("ctrl+n", "tab")
        assert app.formula.value == "=ROUNDDOWN("
        await type_text(pilot, "2.5,0)")
        await pilot.press("escape")  # vi: confirms the edit
        assert app.editing is None
        assert app.book.get_value(app.book.sheets[0], 1, 1) == 2
