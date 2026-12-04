"""Piping the selection or workbook to a shell command (:pipe)."""
import io
import shlex

import openpyxl
import pytest

from termse.io import xlsx
from termse.model.refs import Rect, parse_addr
from termse.ui import pipe
from termse.ui.app import TermSEApp

from .test_ui import _ready


def _book(tmp_path=None):
    book = xlsx.new_workbook()
    s = book.sheets[0]
    for a1, text in {"A1": "name", "B1": "n", "A2": "b, c", "B2": "2", "A3": "a", "B3": "=B2*5"}.items():
        book.set_input(s, *parse_addr(a1), text)
    return book


# ---------------------------------------------------------------------- parsing


def test_parse_flags_and_command():
    o = pipe.parse("-bx  xlsx2csv -  | grep -v x")
    assert (o.background, o.fmt, o.command) == (True, "xlsx", "xlsx2csv -  | grep -v x")
    o = pipe.parse("-rc sort")
    assert (o.replace, o.fmt, o.background) == (True, "csv", False)
    o = pipe.parse("-s -- -weird-command arg")
    assert o.silent and o.command == "-weird-command arg" and o.fmt is None
    assert pipe.parse("less").command == "less"


@pytest.mark.parametrize("text", ["", "-b", "-q cat", "-xc cat", "-x -t cat", "- cat"])
def test_parse_errors(text):
    with pytest.raises(ValueError):
        pipe.parse(text)


def test_parse_output():
    assert pipe.parse_output("a\tb\nc\n", False) == [["a", "b"], ["c"]]
    assert pipe.parse_output('x,"y, z"\r\n1,2\n', True) == [["x", "y, z"], ["1", "2"]]
    assert pipe.parse_output("", False) == []


def test_has_selection():
    book = _book()
    s = book.sheets[0]
    assert not pipe.has_selection(s, Rect(2, 2, 2, 2))
    assert pipe.has_selection(s, Rect(1, 1, 2, 1))
    s.ws.merge_cells("D1:E2")
    assert not pipe.has_selection(s, Rect(1, 4, 2, 5))


# ---------------------------------------------------------------------- payloads


def test_payload_path(tmp_path):
    book = _book()
    s = book.sheets[0]
    with pytest.raises(ValueError):
        pipe.payload(book, s, None, pipe.parse("cat"))
    path = str(tmp_path / "b.xlsx")
    xlsx.save(book, path)
    assert pipe.payload(book, s, None, pipe.parse("cat")) == ((path + "\n").encode(), "path")
    # -p sends the path even with a selection
    assert pipe.payload(book, s, Rect(1, 1, 2, 2), pipe.parse("-p cat"))[0] == (path + "\n").encode()


def test_payload_text_formats():
    book = _book()
    s = book.sheets[0]
    sel = Rect(2, 1, 3, 2)
    assert pipe.payload(book, s, sel, pipe.parse("cat")) == (b"b, c\t2\na\t10\n", "tsv")
    assert pipe.payload(book, s, sel, pipe.parse("-c cat")) == (b'"b, c",2\na,10\n', "csv")
    # no selection: the used range of the sheet
    assert pipe.payload(book, s, None, pipe.parse("-t cat"))[0] == b"name\tn\nb, c\t2\na\t10\n"


def test_payload_all_sheets():
    from termse.model import structure

    book = _book()
    structure.add_sheet(book, "Two")
    two = book.sheets[-1]
    book.set_input(two, 1, 1, "x")
    data, fmt = pipe.payload(book, book.sheets[0], None, pipe.parse("-a cat"))
    assert fmt == "sheets"
    assert data.decode() == "==> Sheet <==\nname\tn\nb, c\t2\na\t10\n\n==> Two <==\nx\n"


def test_payload_xlsx_doesnt_save(tmp_path):
    book = _book()
    path = str(tmp_path / "b.xlsx")
    xlsx.save(book, path)
    book.set_input(book.sheets[0], 2, 2, "7")
    assert book.modified
    data, fmt = pipe.payload(book, book.sheets[0], None, pipe.parse("-x cat"))
    assert fmt == "xlsx"
    assert book.path == path and book.modified
    wb = openpyxl.load_workbook(io.BytesIO(data))
    assert wb.active["B2"].value == 7 and wb.active["B3"].value == "=B2*5"
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    assert wb.active["B3"].value == 35


# ---------------------------------------------------------------------- in the app


async def _pipe(app, pilot, text):
    app.pipe(text)
    await app.workers.wait_for_complete()
    await pilot.pause(0.05)


def _select(app, a1):
    a, _, b = a1.partition(":")
    app._select(Rect.of(*parse_addr(a), *parse_addr(b or a)))


@pytest.mark.asyncio
async def test_app_pipes_path_or_selection(tmp_path):
    path = str(tmp_path / "b.xlsx")
    xlsx.save(_book(), path)
    out = tmp_path / "out.txt"
    app = TermSEApp(path)
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        await _pipe(app, pilot, f"-b cat > {shlex.quote(str(out))}; echo done")
        assert out.read_text() == path + "\n"
        assert "exit 0: done" in app.message
        _select(app, "A2:B3")
        # without -b there's no terminal to hand over in tests, so it runs captured
        await _pipe(app, pilot, f'cat > {shlex.quote(str(out))}; echo "$TSE_RANGE $TSE_FORMAT"')
        assert out.read_text() == "b, c\t2\na\t10\n"
        assert "A2:B3 tsv" in app.message


@pytest.mark.asyncio
async def test_app_pipe_replace_and_undo(tmp_path):
    path = str(tmp_path / "b.xlsx")
    xlsx.save(_book(), path)
    app = TermSEApp(path)
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        s = app.grid.sheet
        get = lambda a1: app.book.get_value(s, *parse_addr(a1))  # noqa: E731
        _select(app, "A1:A3")
        await _pipe(app, pilot, "-r tr a-z A-Z | head -2")
        assert [get("A1"), get("A2"), get("A3")] == ["NAME", "B, C", None]
        assert get("B3") == 10
        assert app.grid.selection == Rect(1, 1, 2, 1)
        await pilot.press("ctrl+z")
        assert [get("A1"), get("A2"), get("A3")] == ["name", "b, c", "a"]
        # a failing command changes nothing
        _select(app, "A1:A3")
        await _pipe(app, pilot, "-r echo X; exit 3")
        assert get("A1") == "name"
        assert "exit 3" in app.message
        # CSV in, CSV out: numbers are parsed like typed input
        _select(app, "B2:B3")
        await _pipe(app, pilot, "-rc sort -rn")
        assert [get("B2"), get("B3")] == [10, 2]


@pytest.mark.asyncio
async def test_vi_shell_and_read(tmp_path):
    path = str(tmp_path / "b.xlsx")
    xlsx.save(_book(), path)
    out = tmp_path / "out.txt"
    app = TermSEApp(path)
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        app.set_vi(True)
        s = app.grid.sheet
        get = lambda a1: app.book.get_value(s, *parse_addr(a1))  # noqa: E731

        async def ex(text):
            app.vi.ex(text)
            await app.workers.wait_for_complete()
            await pilot.pause(0.05)

        # :!cmd runs the command (captured in tests, as there's no terminal) and changes nothing
        await ex(f'!echo "$TSE_SHEET" > {shlex.quote(str(out))}; echo ok')
        assert out.read_text() == s.name + "\n"
        assert "exit 0: ok" in app.message
        assert not app.book.modified
        # :r! cmd writes the output at the cursor as one undo step
        _select(app, "C2")
        await ex(r":r! printf 'x\t1\ny\t2\n'")
        assert [get("C2"), get("D2"), get("C3"), get("D3")] == ["x", 1, "y", 2]
        assert app.grid.selection == Rect(2, 3, 3, 4)
        await pilot.press("u")
        assert get("C2") is None and get("D3") is None
        # :r !cmd spelling; a failing command changes nothing
        _select(app, "A1")
        await ex("r !echo hi; exit 2")
        assert get("A1") == "name" and "exit 2" in app.message
        await ex("read !echo hi")
        assert get("A1") == "hi"
