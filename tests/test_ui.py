"""Scripted UI sessions using Textual's Pilot."""
import openpyxl
import pytest

from termse.model.refs import parse_addr
from termse.ui.app import TermSEApp
from termse.ui.dialogs import ChoiceDialog, InputDialog


async def _ready(app, pilot):
    for _ in range(100):
        await pilot.pause(0.02)
        if app.book is not None and (app.path_arg is None or app.book.path):
            if not app.message.startswith("Opening"):
                break
    await pilot.pause(0.05)


def val(app, a1, sheet=None):
    return app.book.get_value(sheet or app.grid.sheet, *parse_addr(a1))


def screen_text(app) -> str:
    g = app.grid
    return "\n".join(g.render_line(y).text for y in range(g.size.height))


async def type_text(pilot, text):
    keys = []
    for ch in text:
        keys.append({" ": "space", "=": "equals_sign", "(": "left_parenthesis", ")": "right_parenthesis",
                     ":": "colon", "+": "plus", "*": "asterisk", "-": "minus", ",": "comma", ".": "full_stop",
                     '"': "quotation_mark", "/": "slash", "$": "dollar_sign", "%": "percent_sign",
                     "&": "ampersand", "<": "less_than_sign", ">": "greater_than_sign",
                     "'": "apostrophe"}.get(ch, ch))
    await pilot.press(*keys)


@pytest.mark.asyncio
async def test_type_values_and_formulas(tmp_path):
    path = str(tmp_path / "new.xlsx")
    app = TermSEApp(path)
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        await type_text(pilot, "10")
        await pilot.press("enter")
        await type_text(pilot, "32")
        await pilot.press("enter")
        await type_text(pilot, "=A1+A2")
        await pilot.press("enter")
        assert val(app, "A3") == 42
        assert app.grid.active == (4, 1)
        # editing A1 updates A3
        await pilot.press("ctrl+home")
        await type_text(pilot, "20")
        await pilot.press("enter")
        assert val(app, "A3") == 52
        assert "52" in screen_text(app)
        # undo
        await pilot.press("ctrl+z")
        assert val(app, "A3") == 42
        await pilot.press("ctrl+y")
        assert val(app, "A3") == 52
        # save to the path given on the command line
        await pilot.press("ctrl+s")
        await pilot.pause(0.1)
    wb = openpyxl.load_workbook(path)
    assert wb.active["A3"].value == "=A1+A2"
    assert openpyxl.load_workbook(path, data_only=True).active["A3"].value == 52


@pytest.mark.asyncio
async def test_point_mode_builds_references():
    app = TermSEApp()
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        for v in ("1", "2", "3"):
            await type_text(pilot, v)
            await pilot.press("enter")
        # in A4: =SUM( then arrow up 3 times and shift+down twice
        await type_text(pilot, "=SUM(")
        await pilot.press("up", "up", "up", "shift+down", "shift+down")
        assert app.formula.value == "=SUM(A1:A3"
        assert app.point is not None
        await pilot.press("enter")  # auto-closes the parenthesis
        assert app.book.sheets[0].input_text(4, 1) == "=SUM(A1:A3)"
        assert val(app, "A4") == 6


@pytest.mark.asyncio
async def test_arrow_commits_in_enter_mode_and_f2_edits():
    app = TermSEApp()
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        await type_text(pilot, "hello")
        await pilot.press("right")
        assert val(app, "A1") == "hello"
        assert app.grid.active == (1, 2)
        await pilot.press("left", "f2")
        assert app.editing is not None and app.editing.mode == "edit"
        await pilot.press("left", "left")
        await type_text(pilot, "X")
        await pilot.press("enter")
        assert val(app, "A1") == "helXlo"
        # escape cancels
        await pilot.press("up")
        await type_text(pilot, "zzz")
        await pilot.press("escape")
        assert val(app, "A1") == "helXlo"


@pytest.mark.asyncio
async def test_copy_paste_and_fill():
    app = TermSEApp()
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        for v in ("1", "2", "3"):
            await type_text(pilot, v)
            await pilot.press("enter")
        await pilot.press("ctrl+home", "right")
        await type_text(pilot, "=A1*2")
        await pilot.press("enter")
        await pilot.press("up", "ctrl+c", "down", "shift+down", "ctrl+v")
        sheet = app.grid.sheet
        assert sheet.input_text(2, 2) == "=A2*2"
        assert val(app, "B3") == 6
        # fill right
        await pilot.press("ctrl+home", "shift+right", "shift+right", "ctrl+r")
        assert val(app, "C1") == 1


@pytest.mark.asyncio
async def test_sample_file_navigation_and_insert_row(sample_path):
    app = TermSEApp(sample_path)
    async with app.run_test(size=(110, 30)) as pilot:
        await _ready(app, pilot)
        text = screen_text(app)
        assert "Household Budget 2026" in text
        assert "$7,238.75" in text
        assert app.grid.sheet.name == "Budget"
        # Ctrl+Down jumps through the block in column A
        await pilot.press("ctrl+home")
        assert app.grid.active == (4, 2)  # first unfrozen cell (freeze at B4)
        await pilot.press("ctrl+down")
        assert app.grid.active == (9, 2)
        # insert a row above 6 and check totals keep working
        await pilot.press("up", "up", "up", "shift+space")
        await pilot.press("alt+equals_sign")
        await pilot.pause(0.05)
        s = app.grid.sheet
        assert s.input_text(10, 5) == "=SUM(E4:E9)"
        await pilot.press("ctrl+pagedown")
        assert app.grid.sheet.name == "Data"
        assert "Region" in screen_text(app)


@pytest.mark.asyncio
async def test_goto_and_find(sample_path):
    app = TermSEApp(sample_path)
    async with app.run_test(size=(110, 30)) as pilot:
        await _ready(app, pilot)
        await pilot.press("ctrl+g")
        await pilot.pause(0.05)
        assert isinstance(app.screen, InputDialog)
        await type_text(pilot, "Data!I3")
        await pilot.press("enter")
        await pilot.pause(0.05)
        assert app.grid.sheet.name == "Data" and app.grid.active == (3, 9)
        msg = app.find_next("gizmo", case=False, whole=False, formulas=False)
        assert msg == "Found in B6"
        n = app.replace_all("Gadget-X", "Gadget", case=False, whole=True, formulas=False)
        assert n == 2


@pytest.mark.asyncio
async def test_quit_prompts_when_modified():
    app = TermSEApp()
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        await type_text(pilot, "1")
        await pilot.press("enter", "ctrl+q")
        await pilot.pause(0.05)
        assert isinstance(app.screen, ChoiceDialog)
        await pilot.press("escape")
        await pilot.pause(0.05)
        assert app.is_running


@pytest.mark.asyncio
async def test_formula_error_keeps_editing():
    app = TermSEApp()
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        await type_text(pilot, "=1+*")
        await pilot.press("enter")
        assert app.editing is not None  # bad formula is not committed
        await pilot.press("escape")
        assert app.editing is None


@pytest.mark.asyncio
async def test_name_box_defines_and_jumps():
    from termse.model import names

    app = TermSEApp()
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        for v in ("1", "2", "3"):
            await type_text(pilot, v)
            await pilot.press("enter")
        await pilot.press("ctrl+home", "shift+down", "shift+down")
        await pilot.click("#namebox")
        await type_text(pilot, "Stuff")
        await pilot.press("enter")
        assert [n.name for n in names.list_names(app.book)] == ["Stuff"]
        assert app.query_one("#namebox").value == "Stuff"  # selection matches the name
        await pilot.press("right")
        await type_text(pilot, "=SUM(Stuff)")
        await pilot.press("enter")
        assert val(app, "B1") == 6
        # jump back via the name box
        await pilot.click("#namebox")
        await type_text(pilot, "stuff")
        await pilot.press("enter")
        assert app.grid.selection.a1() == "A1:A3"
        assert app.grid.has_focus


@pytest.mark.asyncio
async def test_name_manager_new_edit_delete():
    from termse.ui.dialogs import NameEditDialog, NameManagerDialog

    app = TermSEApp()
    async with app.run_test(size=(110, 32)) as pilot:
        await _ready(app, pilot)
        await type_text(pilot, "=A3*Rate")
        await pilot.press("enter")
        assert str(val(app, "A1")) == "#NAME?"
        await pilot.press("ctrl+f3")
        await pilot.pause(0.1)
        assert isinstance(app.screen, NameManagerDialog)
        await pilot.press("n")
        await pilot.pause(0.1)
        assert isinstance(app.screen, NameEditDialog)
        await type_text(pilot, "Rate")
        await pilot.press("tab")
        await pilot.press("ctrl+a", "ctrl+k")  # clear "Refers to"
        await type_text(pilot, "=0.25")
        await pilot.press("enter")
        await pilot.pause(0.1)
        assert isinstance(app.screen, NameManagerDialog)
        assert val(app, "A1") == 0
        app.book.set_input(app.grid.sheet, 3, 1, "8")
        assert val(app, "A1") == 2
        # edit: rename Rate -> TaxRate, formulas follow
        await pilot.press("e")
        await pilot.pause(0.1)
        await pilot.press("shift+tab")
        await pilot.press("ctrl+a", "ctrl+k")
        await type_text(pilot, "TaxRate")
        await pilot.press("enter")
        await pilot.pause(0.1)
        assert app.grid.sheet.input_text(1, 1) == "=A3*TaxRate"
        # delete -> #NAME?
        await pilot.press("d")
        await pilot.pause(0.1)
        await pilot.press("d")  # "Delete" in the confirmation
        await pilot.pause(0.1)
        assert str(val(app, "A1")) == "#NAME?"
        await pilot.press("escape")
        await pilot.pause(0.05)
        await pilot.press("ctrl+z")
        assert val(app, "A1") == 2


def _many_sheets_file(tmp_path, n=15, hidden=()):
    wb = openpyxl.Workbook()
    wb.active.title = "Sheet01"
    for i in range(2, n + 1):
        wb.create_sheet(f"Sheet{i:02d}")
    for name in hidden:
        wb[name].sheet_state = "hidden"
    path = str(tmp_path / "many.xlsx")
    wb.save(path)
    return path


def _tabs_text(app):
    from termse.ui.widgets import SheetTabs
    tabs = app.query_one("#tabs", SheetTabs)
    return tabs, tabs.render().plain


@pytest.mark.asyncio
async def test_sheet_tabs_scroll(tmp_path):
    app = TermSEApp(_many_sheets_file(tmp_path))
    async with app.run_test(size=(60, 20)) as pilot:
        await _ready(app, pilot)
        tabs, text = _tabs_text(app)
        assert text.startswith(" Sheet01 ") and "▶" in text and "◀" not in text
        assert "Sheet15" not in text
        # Switching to an off-screen sheet scrolls the strip so the active tab shows.
        for _ in range(14):
            await pilot.press("ctrl+pagedown")
        await pilot.pause()
        assert app.grid.sheet.name == "Sheet15"
        tabs, text = _tabs_text(app)
        assert "Sheet15" in text and "◀" in text and "▶" not in text and "Sheet01" not in text
        # Mouse wheel / arrows scroll without changing the active sheet.
        tabs.scroll_tabs(-100)
        tabs, text = _tabs_text(app)
        assert tabs.offset_idx == 0 and "Sheet01" in text and app.grid.sheet.name == "Sheet15"
        await pilot.click("#tabs", offset=(1, 0))  # on Sheet01's tab
        assert app.grid.sheet.name == "Sheet01"
        right = next(x0 for x0, _, idx in tabs._spans if idx == -3)
        await pilot.click("#tabs", offset=(right + 1, 0))
        assert tabs.offset_idx == 1 and app.grid.sheet.name == "Sheet01"
        tabs, text = _tabs_text(app)
        assert text.startswith("◀ ")
        left = next(x0 for x0, _, idx in tabs._spans if idx == -2)
        await pilot.click("#tabs", offset=(left, 0))
        assert tabs.offset_idx == 0
        # Can't scroll past the point where the last tab is shown.
        tabs.scroll_tabs(100)
        _, text = _tabs_text(app)
        assert "Sheet15" in text
        offset = tabs.offset_idx
        tabs.scroll_tabs(1)
        assert tabs.offset_idx == offset


@pytest.mark.asyncio
async def test_sheet_tabs_fit_without_arrows(tmp_path):
    app = TermSEApp(_many_sheets_file(tmp_path, n=3))
    async with app.run_test(size=(100, 20)) as pilot:
        await _ready(app, pilot)
        _, text = _tabs_text(app)
        assert "◀" not in text and "▶" not in text and "Sheet03" in text


@pytest.mark.asyncio
async def test_goto_sheet_picker(tmp_path):
    from textual.command import CommandPalette
    app = TermSEApp(_many_sheets_file(tmp_path, hidden=("Sheet12",)))
    async with app.run_test(size=(80, 24)) as pilot:
        await _ready(app, pilot)
        app.goto_sheet()
        await pilot.pause(0.1)
        assert isinstance(app.screen, CommandPalette)
        await type_text(pilot, "Sheet14")
        await pilot.pause(0.3)
        await pilot.press("down", "enter")
        await pilot.pause(0.1)
        assert app.grid.sheet.name == "Sheet14"
        _, text = _tabs_text(app)
        assert "Sheet14" in text
        # Picking a hidden sheet unhides it.
        app.goto_sheet()
        await pilot.pause(0.1)
        await type_text(pilot, "Sheet12")
        await pilot.pause(0.3)
        await pilot.press("down", "enter")
        await pilot.pause(0.1)
        assert app.grid.sheet.name == "Sheet12"
        assert app.grid.sheet.ws.sheet_state == "visible"


@pytest.mark.asyncio
async def test_save_as_csv_asks_and_failed_save_keeps_path(tmp_path):
    app = TermSEApp()
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        await type_text(pilot, "=1+1")
        await pilot.press("enter")
        csv_path = str(tmp_path / "out.csv")
        app.action_save_as(default=csv_path)
        await pilot.pause(0.05)
        await pilot.press("enter")  # accept the file name
        await pilot.pause(0.05)
        assert isinstance(app.screen, ChoiceDialog)  # "CSV keeps only the current sheet..."
        await pilot.press("escape")
        await pilot.pause(0.05)
        assert app.book.path is None
        assert not (tmp_path / "out.csv").exists()
        app.action_save_as(default=str(tmp_path / "missing" / "dir" / "out.xlsx"))
        await pilot.pause(0.05)
        await pilot.press("enter")
        await pilot.pause(0.05)
        assert app.book.path is None  # the save failed
        app.action_save_as(default=csv_path)
        await pilot.pause(0.05)
        await pilot.press("enter")
        await pilot.pause(0.05)
        await pilot.press("enter")  # Save CSV
        await pilot.pause(0.05)
        assert app.book.path == csv_path
        assert (tmp_path / "out.csv").read_text().strip() == "2"


@pytest.mark.asyncio
async def test_name_manager_search():
    from textual.widgets import DataTable, Input

    from termse.model import names
    from termse.ui.dialogs import NameEditDialog, NameManagerDialog

    app = TermSEApp()
    async with app.run_test(size=(110, 32)) as pilot:
        await _ready(app, pilot)
        b, s = app.book, app.grid.sheet
        for n, ref in [("TaxRate", "$A$1"), ("Sales", "$B$1:$B$9"), ("Costs", "$C$1:$C$9"), ("SalesTax", "$D$1")]:
            names.set_name(b, n, ref, None, s)
        await pilot.press("ctrl+f3")
        await pilot.pause(0.1)
        dlg = app.screen
        assert isinstance(dlg, NameManagerDialog)
        table = dlg.query_one("#table", DataTable)
        shown = lambda: [info.name for info, _ in dlg._items]  # noqa: E731
        assert len(shown()) == 4
        await pilot.press("slash")
        await type_text(pilot, "tax")  # letters go to the search box, not the n/e/d/g/f keys
        await pilot.pause(0.05)
        assert sorted(shown()) == ["SalesTax", "TaxRate"]
        assert "2 of 4" in str(dlg.query_one("#msg").render())
        await pilot.press("down")  # moves through the matches from the search box
        assert dlg._current().name == shown()[1]
        await pilot.press("enter")  # back to the list, filter kept
        await pilot.pause(0.05)
        assert table.has_focus and len(shown()) == 2
        await pilot.press("e")
        await pilot.pause(0.1)
        assert isinstance(app.screen, NameEditDialog)
        await pilot.press("escape")
        await pilot.pause(0.1)
        await pilot.press("slash")
        await pilot.press("ctrl+a", "ctrl+k")
        await type_text(pilot, "$c$")  # matches the reference too
        await pilot.pause(0.05)
        assert shown() == ["Costs"]
        await pilot.press("escape")  # clears the search, dialog stays
        await pilot.pause(0.05)
        assert app.screen is dlg and table.has_focus and len(shown()) == 4
        # a new name the filter would hide clears the filter so it can be seen
        await pilot.press("slash")
        await type_text(pilot, "tax")
        await pilot.press("enter", "n")
        await pilot.pause(0.1)
        assert isinstance(app.screen, NameEditDialog)
        await type_text(pilot, "Zed")
        await pilot.press("enter")
        await pilot.pause(0.1)
        assert app.screen is dlg and len(shown()) == 5 and dlg._current().name == "Zed"
        assert dlg.query_one("#search", Input).value == ""
        await pilot.press("escape")
        await pilot.pause(0.05)
        assert not isinstance(app.screen, NameManagerDialog)


@pytest.mark.asyncio
async def test_fit_name_and_expand_table_commands():
    from termse.model import names, tables
    from termse.model.refs import Rect
    from termse.ui.dialogs import NameManagerDialog

    app = TermSEApp()
    async with app.run_test(size=(110, 32)) as pilot:
        await _ready(app, pilot)
        b, s = app.book, app.grid.sheet
        with b.transaction("put", None):
            for r in range(1, 6):
                b.set_raw(s, r, 1, r)
            for r, row in enumerate([["Item", "Qty"], ["a", 1], ["b", 2], ["c", 3]], 1):
                for c, x in enumerate(row, 3):
                    b.set_raw(s, r, c, x)
        names.set_name(b, "Vals", "$A$1:$A$2", None, s)
        tables.create(b, s, Rect(1, 3, 2, 4))
        app.grid.set_cursor(1, 1)
        app.fit_name_command()  # the cursor is in Vals
        assert names.list_names(b)[0].refers_to == "=Sheet!$A$1:$A$5"
        names.set_name(b, "Vals", "$A$1:$A$2", None, s, old=("Vals", None))
        await pilot.press("ctrl+f3")
        await pilot.pause(0.1)
        assert isinstance(app.screen, NameManagerDialog)
        await pilot.press("f")
        await pilot.pause(0.1)
        assert names.list_names(b)[0].refers_to == "=Sheet!$A$1:$A$5"
        await pilot.press("escape")
        await pilot.pause(0.05)
        app.grid.set_cursor(4, 3)  # in the data below the table
        titles = [c.title for c in app.get_system_commands(app.screen)]
        assert "Table: expand down to data" in titles and "Fit named range to data" in titles
        app.table_command("expand")
        assert tables.find_table(b, "Table1").g.rect == Rect(1, 3, 4, 4)
        assert app.message == "Expanded Table1 by 2 rows to C1:D4"


@pytest.mark.asyncio
async def test_ctrl_keys_move_in_menus(tmp_path):
    from textual.command import CommandList, CommandPalette
    from textual.widgets import DataTable
    from termse.model import names
    from termse.ui.dialogs import NameManagerDialog

    app = TermSEApp(_many_sheets_file(tmp_path))
    async with app.run_test(size=(80, 24)) as pilot:
        await _ready(app, pilot)
        app.goto_sheet()
        await pilot.pause(0.1)
        assert isinstance(app.screen, CommandPalette)
        await type_text(pilot, "Sheet")
        await pilot.pause(0.3)
        cl = app.screen.query_one(CommandList)
        await pilot.press("down")
        start = cl.highlighted
        await pilot.press("ctrl+j", "ctrl+n")
        assert cl.highlighted == start + 2
        await pilot.press("ctrl+k")
        assert cl.highlighted == start + 1
        await pilot.press("ctrl+p")  # moves up rather than opening another palette
        assert cl.highlighted == start
        assert isinstance(app.screen, CommandPalette)
        await pilot.press("escape")
        await pilot.pause(0.1)

        b, s = app.book, app.grid.sheet
        for n in ("Aa", "Bb", "Cc"):
            names.set_name(b, n, "$A$1", None, s)
        await pilot.press("ctrl+f3")
        await pilot.pause(0.1)
        assert isinstance(app.screen, NameManagerDialog)
        table = app.screen.query_one(DataTable)
        await pilot.press("ctrl+n", "ctrl+j")
        assert table.cursor_row == 2
        await pilot.press("ctrl+p", "ctrl+k")
        assert table.cursor_row == 0
        await pilot.press("escape")
        await pilot.pause(0.1)

        # Outside menus the keys keep their meaning: ctrl+p opens the palette.
        await pilot.press("ctrl+p")
        await pilot.pause(0.1)
        assert isinstance(app.screen, CommandPalette)


@pytest.mark.asyncio
async def test_dump_and_set_sizes(tmp_path):
    path = str(tmp_path / "sizes.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.column_dimensions["B"].width = 20
    ws.row_dimensions[3].height = 30
    wb.save(path)
    app = TermSEApp(path)
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        g, book = app.grid, app.book
        sheet = g.sheet
        # one row: column widths
        g.set_cursor(1, 1)
        g.set_cursor(1, 3, extend=True)
        app.dump_sizes()
        assert val(app, "B1") == 20 and val(app, "A1") == sheet.col_width(1)[0]
        # one column: row heights
        g.set_cursor(2, 5)
        g.set_cursor(4, 5, extend=True)
        app.dump_sizes()
        assert [val(app, a) for a in ("E2", "E3", "E4")] == [15, 30, 15]
        # neither: refused
        g.set_cursor(1, 1)
        g.set_cursor(2, 2, extend=True)
        app.set_sizes()
        assert "single row" in app.message
        # set widths from the dumped row (one cell edited, one not a number)
        with book.transaction("t"):
            book.set_raw(sheet, 1, 1, 12)
            book.set_raw(sheet, 1, 3, "wide")
        g.set_cursor(1, 1)
        g.set_cursor(1, 3, extend=True)
        app.set_sizes()
        assert sheet.col_width(1)[0] == 12 and sheet.col_width(2)[0] == 20
        assert "skipped 1" in app.message
        # set heights from a formula, as one undo step
        with book.transaction("t"):
            book.set_raw(sheet, 2, 5, "=E3*2")
        g.set_cursor(2, 5)
        g.set_cursor(4, 5, extend=True)
        app.set_sizes()
        assert sheet.row_height(2) == 60 and sheet.row_height(4) == 15
        book.undo.undo()
        assert sheet.row_height(2) == 15 and sheet.ws.row_dimensions[2].ht is None
        book.undo.redo()
        await pilot.press("ctrl+s")
        await pilot.pause(0.1)
    ws = openpyxl.load_workbook(path).active
    assert ws.row_dimensions[2].height == 60 and ws.column_dimensions["A"].width == 12


@pytest.mark.asyncio
async def test_cycle_number_format(tmp_path):
    from termse import settings

    app = TermSEApp(str(tmp_path / "new.xlsx"))
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        await type_text(pilot, "654321")
        await pilot.press("enter", "up")
        fmt = lambda: app.grid.sheet.number_format(1, 1)
        await pilot.press("alt+f")
        assert fmt() == "#,##0"
        assert "654,321" in screen_text(app)
        await pilot.press("alt+f")
        assert fmt() == "#,##0,"
        assert " 654│" in screen_text(app)
        await pilot.press("alt+f")
        assert fmt() == "#,##0,,"
        await pilot.press("alt+f")
        assert fmt() == "#,##0"
        await pilot.press("alt+shift+f")
        assert fmt() == "#,##0,,"
        await pilot.press("ctrl+z")
        assert fmt() == "#,##0"
        # a custom cycle from settings, re-read on each press
        settings.update(format_cycle=['"$"#,##0.0,,"M"', "0%"])
        await pilot.press("alt+f")
        assert fmt() == '"$"#,##0.0,,"M"'
        assert "$0.7M" in screen_text(app)
        await pilot.press("alt+f")
        assert fmt() == "0%"
        await pilot.press("alt+f")
        assert fmt() == '"$"#,##0.0,,"M"'
