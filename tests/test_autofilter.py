"""AutoFilter: criteria, hiding rows, undo, round-trips and SUBTOTAL/AGGREGATE over hidden rows."""
import datetime as dt

import openpyxl
import pytest
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.filters import CustomFilter, CustomFilters, FilterColumn, Filters
from openpyxl.worksheet.table import Table

from termse.io import xlsx
from termse.io.xlsx import new_workbook
from termse.model import autofilter as af
from termse.model import structure
from termse.model.refs import Rect, parse_addr
from termse.ui.app import TermSEApp
from tests.test_ui import _ready, screen_text, type_text, val

DATA = [("Region", "Product", "Sales"),
        ("East", "A", 10), ("West", "B", 5), ("East", "B", 7), ("West", "A", 3), ("East", "A", 1)]


def make(rows=DATA, start=1):
    book = new_workbook()
    s = book.sheets[0]
    with book.transaction("data"):
        for i, row in enumerate(rows):
            for j, v in enumerate(row):
                book.set_input(s, start + i, 1 + j, str(v) if v is not None else "")
    return book, s


def hidden(s, r1=1, r2=20):
    return [r for r in range(r1, r2 + 1) if s.row_hidden(r)]


def flt(book, s):
    f = af.sheet_filter(book, s)
    assert f is not None
    return f


def test_checklist_filter_hides_rows_and_undoes():
    book, s = make()
    f = af.create(book, s, Rect(1, 1, 6, 3))
    assert s.ws.auto_filter.ref == "A1:C6"
    info = af.column_info(book, f, 0)
    assert [i.text for i in info.items] == ["East", "West"] and info.kind == "text"
    assert af.set_column(book, f, 0, af.checklist_filter(info, {"east"}, False, set())) == (3, 5)
    assert hidden(s) == [3, 5]
    assert s.ws.sheet_properties.filterMode
    # the dropdown now shows West unticked
    info = af.column_info(book, flt(book, s), 0)
    assert [(i.text, i.checked) for i in info.items] == [("East", True), ("West", False)]
    assert af.describe(flt(book, s).column(0)) == "Values: East"
    book.undo.undo()
    assert hidden(s) == [] and not s.ws.auto_filter.filterColumn
    book.undo.redo()
    assert hidden(s) == [3, 5]
    af.clear_all(book, flt(book, s))
    assert hidden(s) == [] and not s.ws.sheet_properties.filterMode


def test_columns_combine_and_filter_extends_over_new_rows():
    book, s = make()
    f = af.create(book, s, Rect(1, 1, 6, 3))
    af.set_column(book, f, 0, af.value_filter(book, s, 2, 1))  # East
    book.set_input(s, 7, 1, "East")
    book.set_input(s, 7, 3, "100")
    f = flt(book, s)
    af.set_column(book, f, 2, af.custom_filter([af.condition("is greater than", 5)], False))
    assert s.ws.auto_filter.ref == "A1:C7"
    assert hidden(s) == [3, 5, 6]


def test_custom_conditions_with_wildcards():
    rows = [("Name",), ("apple",), ("Banana",), ("cherry",), ("grape",), (None,), ("*star",)]
    book, s = make(rows)
    f = af.create(book, s, Rect(1, 1, 7, 1))

    def shown(conds, both=False):
        af.set_column(book, flt(book, s), 0, af.custom_filter(conds, both))
        return [book.get_value(s, r, 1) for r in range(2, 8) if not s.row_hidden(r)]

    C = af.condition
    assert shown([C("begins with", "b")]) == ["Banana"]
    assert shown([C("contains", "an")]) == ["Banana"]
    assert shown([C("ends with", "e"), C("begins with", "c")]) == ["apple", "cherry", "grape"]
    assert shown([C("does not contain", "a")]) == ["cherry", None]
    assert shown([C("is greater than", "c"), C("is less than", "h")], both=True) == ["cherry", "grape"]
    assert shown([C("begins with", "*")]) == ["*star"]  # a literal *, not a wildcard
    # "(Non blanks)" as Excel writes it
    fc = FilterColumn(colId=0, customFilters=CustomFilters(customFilter=[CustomFilter(operator="notEqual",
                                                                                         val=" ")]))
    af.set_column(book, flt(book, s), 0, fc)
    assert hidden(s) == [6]
    assert f.r1 == 1


def test_numbers_top10_and_average():
    rows = [("N",)] + [(n,) for n in (5, 1, 9, 3, 7, 9, 2, 8, 4, 6)]
    book, s = make(rows)
    f = af.create(book, s, Rect(1, 1, 11, 1))

    def shown(fc):
        af.set_column(book, flt(book, s), 0, fc)
        return sorted(book.get_value(s, r, 1) for r in range(2, 12) if not s.row_hidden(r))

    assert shown(af.top10_filter(2)) == [9, 9]  # ties at the cutoff are kept
    assert flt(book, s).column(0).top10.filterVal == 9
    assert shown(af.top10_filter(3, top=False)) == [1, 2, 3]
    assert shown(af.top10_filter(30, percent=True)) == [8, 9, 9]
    assert shown(af.dynamic_filter("aboveAverage")) == [6, 7, 8, 9, 9]
    assert flt(book, s).column(0).dynamicFilter.val == pytest.approx(5.4)
    assert shown(af.custom_filter([af.condition("is greater than or equal to", 4),
                                   af.condition("is less than or equal to", 6)], True)) == [4, 5, 6]
    assert f.c1 == 1


def test_number_values_match_displayed_text():
    rows = [("Price",), (1.5,), (2.25,), (1.5,)]
    book, s = make(rows)
    for r in (2, 3, 4):
        s.ws.cell(r, 1).number_format = '"$"0.00'
    f = af.create(book, s, Rect(1, 1, 4, 1))
    info = af.column_info(book, f, 0)
    assert [i.text for i in info.items] == ["$1.50", "$2.25"] and info.kind == "number"
    af.set_column(book, f, 0, af.checklist_filter(info, {"$2.25"}, False, set()))
    assert hidden(s) == [2, 4]
    assert flt(book, s).column(0).filters.filter == ["$2.25"]


def test_dates_group_items_and_periods(monkeypatch):
    monkeypatch.setattr(af, "today", lambda: dt.date(2026, 12, 12))
    rows = [("When",), ("2026-12-01",), ("2026-12-12",), ("2026-11-30",), ("2025-03-04",), ("2026-12-13",)]
    book, s = make(rows)
    f = af.create(book, s, Rect(1, 1, 6, 1))
    info = af.column_info(book, f, 0)
    assert info.kind == "date" and list(info.days) == [(2025, 3, 4), (2026, 11, 30), (2026, 12, 1),
                                                         (2026, 12, 12), (2026, 12, 13)]
    # all of December 2026 ticked becomes one month item
    fc = af.checklist_filter(info, set(), False, {(2026, 12, 1), (2026, 12, 12), (2026, 12, 13)})
    assert [(g.year, g.month, g.dateTimeGrouping) for g in fc.filters.dateGroupItem] == [(2026, 12, "month")]
    af.set_column(book, f, 0, fc)
    assert hidden(s) == [4, 5]

    def shown(kind):
        af.set_column(book, flt(book, s), 0, af.dynamic_filter(kind))
        return [r for r in range(2, 7) if not s.row_hidden(r)]

    assert shown("today") == [3]
    assert shown("tomorrow") == [6]
    assert shown("thisWeek") == [3]  # Sunday 6 Dec - Saturday 12 Dec
    assert shown("nextWeek") == [6]
    assert shown("lastMonth") == [4]
    assert shown("thisYear") == [2, 3, 4, 6]
    assert shown("lastYear") == [5]
    assert shown("yearToDate") == [2, 3, 4]
    assert shown("Q1") == [5]
    assert shown("M12") == [2, 3, 6]
    d = flt(book, s).column(0).dynamicFilter
    assert d.type == "M12"
    shown("thisMonth")
    d = flt(book, s).column(0).dynamicFilter
    assert d.valIso == dt.datetime(2026, 12, 1) and d.maxValIso == dt.datetime(2027, 1, 1)
    # date conditions compare serials
    serial = book.get_value(s, 3, 1)
    af.set_column(book, flt(book, s), 0, af.custom_filter([af.condition("is after", serial)], False))
    assert [r for r in range(2, 7) if not s.row_hidden(r)] == [6]


def test_colour_filters():
    book, s = make()
    yellow = PatternFill("solid", fgColor="FFFFFF00")
    s.ws.cell(3, 3).fill = yellow
    s.ws.cell(5, 3).fill = yellow
    s.ws.cell(4, 3).font = Font(color="FFFF0000")
    f = af.create(book, s, Rect(1, 1, 6, 3))
    info = af.column_info(book, f, 2)
    assert set(info.fills) == {None, "FFFF00"} and "FF0000" in info.fonts
    af.set_column(book, f, 2, af.color_filter(book, "FFFF00"))
    assert hidden(s) == [2, 4, 6]
    af.set_column(book, flt(book, s), 2, af.color_filter(book, None))
    assert hidden(s) == [3, 5]
    af.set_column(book, flt(book, s), 2, af.color_filter(book, "FF0000", fill=False))
    assert hidden(s) == [2, 3, 5, 6]


def test_subtotal_and_aggregate_skip_hidden_rows():
    book, s = make()
    with book.transaction("f"):
        book.set_input(s, 8, 3, "=SUBTOTAL(9,C2:C6)")
        book.set_input(s, 9, 3, "=SUBTOTAL(109,C2:C6)")
        book.set_input(s, 10, 3, "=SUM(C2:C6)")
        book.set_input(s, 11, 3, "=SUBTOTAL(9,C2:C10)")  # ignores the subtotals above, not the SUM
        book.set_input(s, 12, 3, "=AGGREGATE(9,5,C2:C6)")
        book.set_input(s, 13, 3, "=AGGREGATE(9,4,C2:C6)")
        book.set_input(s, 14, 3, "=SUBTOTAL(2,C2:C6)")
        book.set_input(s, 15, 3, "=AGGREGATE(14,1,C2:C6,1)")
    get = lambda a1: book.get_value(s, *parse_addr(a1))
    assert [get(a) for a in ("C8", "C9", "C10", "C11", "C12", "C13")] == [26, 26, 26, 52, 26, 26]
    # hide row 2 (10) by hand: only the 10x codes and AGGREGATE option 5 skip it
    s.ws.row_dimensions[2].hidden = True
    book.visibility_changed()
    assert [get(a) for a in ("C8", "C9", "C10", "C12", "C13", "C14", "C15")] == [26, 16, 26, 16, 26, 5, 7]
    s.ws.row_dimensions[2].hidden = False
    # filter out West (5 and 3): every SUBTOTAL skips filtered rows
    f = af.create(book, s, Rect(1, 1, 6, 3))
    af.set_column(book, f, 0, af.value_filter(book, s, 2, 1))
    assert [get(a) for a in ("C8", "C9", "C10", "C12", "C13", "C14")] == [18, 18, 26, 18, 26, 3]
    assert s.row_filtered(3) and not s.row_filtered(2)
    book.undo.undo()
    assert get("C8") == 26


def test_table_filter_and_totals_row():
    rows = DATA + [("Total", None, None)]
    book, s = make(rows)
    t = Table(displayName="Sales", ref="A1:C7", totalsRowCount=1)
    from openpyxl.worksheet.table import TableColumn
    t._initialise_columns()
    for tc, name in zip(t.tableColumns, ("Region", "Product", "Sales")):
        tc.name = name
    t.autoFilter = None
    s.ws.add_table(t)
    book.invalidate_tables()
    book.set_input(s, 7, 3, "=SUBTOTAL(109,Sales[Sales])")
    assert book.get_value(s, 7, 3) == 26
    assert af.filters_of(book, s) == []
    f = af.create(book, s, Rect(1, 1, 7, 3), table=t.name)
    assert s.ws.tables["Sales"].autoFilter.ref == "A1:C6"
    assert (f.r1, f.r2) == (1, 6)
    af.set_column(book, f, 1, af.value_filter(book, s, 2, 2))  # Product A
    assert hidden(s) == [3, 4] and book.get_value(s, 7, 3) == 14
    assert af.marks(book, s).buttons[(1, 2)] is True
    af.remove(book, af.filters_of(book, s)[0])
    assert s.ws.tables["Sales"].autoFilter is None and hidden(s) == []
    assert book.get_value(s, 7, 3) == 26
    book.undo.undo()
    assert hidden(s) == [3, 4] and s.ws.tables["Sales"].autoFilter.filterColumn


def test_round_trip(tmp_path):
    book, s = make()
    f = af.create(book, s, Rect(1, 1, 6, 3))
    af.set_column(book, f, 0, af.value_filter(book, s, 3, 1))  # West
    af.set_column(book, flt(book, s), 2, af.custom_filter([af.condition("is greater than", 3)], False))
    path = str(tmp_path / "f.xlsx")
    xlsx.save(book, path)
    ws = openpyxl.load_workbook(path).active
    assert ws.auto_filter.ref == "A1:C6" and [fc.colId for fc in ws.auto_filter.filterColumn] == [0, 2]
    assert ws.sheet_properties.filterMode
    assert [r for r in range(1, 7) if ws.row_dimensions[r].hidden] == [2, 4, 5, 6]
    book2 = xlsx.load(path)
    s2 = book2.sheets[0]
    m = af.marks(book2, s2)
    assert m.buttons == {(1, 1): True, (1, 2): False, (1, 3): True} and m.spans == [(2, 6)]
    # editing doesn't re-filter; reapply does
    book2.set_input(s2, 2, 1, "West")
    assert s2.row_hidden(2)
    af.reapply(book2, flt(book2, s2))
    assert hidden(s2) == [4, 5, 6]


def test_column_insert_and_delete_shift_criteria():
    book, s = make()
    f = af.create(book, s, Rect(1, 1, 6, 3))
    af.set_column(book, f, 2, af.top10_filter(2))
    structure.insert(book, s, "col", 2, 1)
    assert s.ws.auto_filter.ref == "A1:D6"
    assert [fc.colId for fc in s.ws.auto_filter.filterColumn] == [3]
    structure.delete(book, s, "col", 4, 1)
    assert s.ws.auto_filter.ref == "A1:C6" and s.ws.auto_filter.filterColumn == []
    book.undo.undo()
    assert [fc.colId for fc in s.ws.auto_filter.filterColumn] == [3]


def test_icon_filter_keeps_hidden_rows():
    from openpyxl.worksheet.filters import IconFilter

    book, s = make()
    f = af.create(book, s, Rect(1, 1, 6, 3))
    s.ws.auto_filter.filterColumn = [FilterColumn(colId=2, iconFilter=IconFilter(iconSet="3Arrows", iconId=0))]
    s.ws.row_dimensions[4].hidden = True
    book.filter_gen += 1
    af.set_column(book, flt(book, s), 0, af.value_filter(book, s, 2, 1))  # East
    assert hidden(s) == [3, 4, 5]
    assert af.describe(flt(book, s).column(2)).startswith("Icon")
    assert f.table is None


# --------------------------------------------------------------------------- UI


def _write(tmp_path, with_filter=True):
    wb = openpyxl.Workbook()
    ws = wb.active
    for row in DATA:
        ws.append(row)
    if with_filter:
        ws.auto_filter.ref = "A1:C6"
    path = str(tmp_path / "f.xlsx")
    wb.save(path)
    return path


@pytest.mark.asyncio
async def test_ui_dropdown_filters_rows(tmp_path):
    from termse.ui.filterdialog import FilterDialog

    app = TermSEApp(_write(tmp_path))
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        assert "Region▾" in screen_text(app).replace(" ", "")
        await pilot.press("alt+down")
        await pilot.pause(0.05)
        dlg = app.screen
        assert isinstance(dlg, FilterDialog)
        # (Select All), East, West: untick West
        await pilot.press("down", "down", "space", "enter")
        await pilot.pause(0.05)
        s = app.grid.sheet
        assert hidden(s) == [3, 5]
        assert "3 of 5 records found" in app.message
        assert "▼" in screen_text(app)
        assert "West" not in screen_text(app)
        await pilot.press("ctrl+z")
        assert hidden(s) == []
        # mouse: click the button on C1
        L = app.grid.layout()
        x = next(cx + w - 2 for c, cx, w in L.cols if c == 3)
        await pilot.click(app.grid, offset=(x, L.co_h + 1))
        await pilot.pause(0.05)
        assert isinstance(app.screen, FilterDialog)
        # typing searches; Enter keeps just the matches
        await type_text(pilot, "10")
        await pilot.press("enter")
        await pilot.pause(0.05)
        assert hidden(s) == [3, 4, 5, 6]


@pytest.mark.asyncio
async def test_ui_toggle_and_conditions(tmp_path):
    from termse.ui.filterdialog import ConditionDialog, MenuDialog

    app = TermSEApp(_write(tmp_path, with_filter=False))
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        s = app.grid.sheet
        await pilot.press("alt+l")
        assert s.ws.auto_filter.ref == "A1:C6"
        await pilot.press("right", "right", "alt+down")
        await pilot.pause(0.05)
        # the menu: Clear (disabled), Number Filters
        app.screen.query_one("#menu").focus()
        await pilot.press("down", "enter")
        await pilot.pause(0.05)
        assert isinstance(app.screen, MenuDialog)
        await pilot.press("down", "down", "enter")  # Greater Than…
        await pilot.pause(0.05)
        assert isinstance(app.screen, ConditionDialog)
        await type_text(pilot, "5")
        await pilot.press("enter")
        await pilot.pause(0.05)
        assert hidden(s) == [3, 5, 6]
        assert "2 of 5 records found" in app.message
        assert af.describe(flt(app.book, s).column(2)) == "> 5"
        await pilot.press("ctrl+alt+l")
        assert hidden(s) == [3, 5, 6]
        await pilot.press("alt+l")
        assert not s.ws.auto_filter.ref and hidden(s) == []


@pytest.mark.asyncio
async def test_vi_filter_commands(tmp_path):
    app = TermSEApp(_write(tmp_path, with_filter=False), vi=True)
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        s = app.grid.sheet
        app.vi.ex("filter")
        assert s.ws.auto_filter.ref == "A1:C6"
        app.grid.set_cursor(3, 1)
        app.vi.ex("filter value")
        assert hidden(s) == [2, 4, 6]
        app.vi.ex("filter!")
        assert hidden(s) == []
        app.vi.ex("filter")
        assert not s.ws.auto_filter.ref
        assert val(app, "A1") == "Region"
