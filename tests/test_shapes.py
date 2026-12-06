"""Text boxes read from drawings and shown read-only (markers, status bar, Alt+F10 list)."""
import zipfile

import openpyxl
import pytest

from termse.io import xlsx
from termse.io.drawings import parse_drawing
from termse.model import structure
from termse.ui.app import TermSEApp

from .test_ui import _ready, screen_text

_NS = ('xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
       'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
       'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
       'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"')


def _sp(name, *paras, hidden=False):
    body = "".join(f"<a:p><a:r><a:t>{p}</a:t></a:r></a:p>" for p in paras)
    h = ' hidden="1"' if hidden else ""
    return (f'<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="{name}"{h}/><xdr:cNvSpPr/></xdr:nvSpPr>'
            f'<xdr:spPr/>' + (f'<xdr:txBody><a:bodyPr/>{body}</xdr:txBody>' if paras else "") + '</xdr:sp>')


def _anchor(r0, c0, r1, c1, inner, row_off=10):
    return (f'<xdr:twoCellAnchor><xdr:from><xdr:col>{c0}</xdr:col><xdr:colOff>0</xdr:colOff>'
            f'<xdr:row>{r0}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
            f'<xdr:to><xdr:col>{c1}</xdr:col><xdr:colOff>10</xdr:colOff><xdr:row>{r1}</xdr:row>'
            f'<xdr:rowOff>{row_off}</xdr:rowOff></xdr:to>{inner}<xdr:clientData/></xdr:twoCellAnchor>')


DRAWING = (
    f'<?xml version="1.0" encoding="UTF-8"?><xdr:wsDr {_NS}>'
    # C3:D5, two paragraphs, brackets that must not be read as markup
    + _anchor(2, 2, 4, 3, _sp("TextBox 1", "𝐸[𝑥]=𝑃(1+𝑅)", "second line"))
    # a group of two boxes at F2
    + _anchor(1, 5, 2, 6, '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="3" name="Group 4"/><xdr:cNvGrpSpPr/>'
              '</xdr:nvGrpSpPr><xdr:grpSpPr/>' + _sp("A", "left") + _sp("B", "right") + '</xdr:grpSp>')
    # an arrow with no text and a hidden box: not listed
    + _anchor(9, 0, 10, 1, _sp("Arrow 5"))
    + _anchor(9, 2, 10, 3, _sp("Hidden 6", "secret", hidden=True))
    # an equation: OMML for Excel 2010+, plain linear text in the fallback; ends at row 8's top edge
    + _anchor(5, 1, 7, 1, '<mc:AlternateContent><mc:Choice Requires="a14">' + _sp("TextBox 7", "omml")
              + '</mc:Choice><mc:Fallback>' + _sp("TextBox 7", "g(s)=√s") + '</mc:Fallback></mc:AlternateContent>',
              row_off=0)
    + '</xdr:wsDr>')


def make_file(path):
    """An xlsx with DRAWING attached to its first sheet (openpyxl can't write shapes itself)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws["A1"] = 1
    for r in range(2, 12):
        ws.cell(row=r, column=1, value=r)
    wb.create_sheet("Other")["A1"] = "x"
    tmp = str(path) + ".tmp"
    wb.save(tmp)
    with zipfile.ZipFile(tmp) as zin, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                data = data.replace(b"</worksheet>", b'<drawing r:id="rIdDr1"/></worksheet>')
                if b"xmlns:r=" not in data:
                    data = data.replace(b"<worksheet ", b'<worksheet xmlns:r="http://schemas.openxmlformats.org/'
                                                        b'officeDocument/2006/relationships" ', 1)
            elif item.filename == "[Content_Types].xml":
                data = data.replace(b"</Types>", b'<Override PartName="/xl/drawings/drawing1.xml" ContentType='
                                                 b'"application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>')
            zout.writestr(item, data)
        zout.writestr("xl/worksheets/_rels/sheet1.xml.rels",
                      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/'
                      'package/2006/relationships"><Relationship Id="rIdDr1" Type="http://schemas.openxmlformats.org/'
                      'officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>')
        zout.writestr("xl/drawings/drawing1.xml", DRAWING)
    return str(path)


def _boxes(sheet):
    return [(s.name, s.text, s.r1, s.c1, s.r2, s.c2) for s in sheet.shapes]


def test_parse_drawing():
    got = [(s.name, s.text, s.r1, s.c1, s.r2, s.c2) for s in parse_drawing(DRAWING.encode())]
    assert got == [
        ("TextBox 1", "𝐸[𝑥]=𝑃(1+𝑅)\nsecond line", 3, 3, 5, 4),
        ("Group 4", "left\nright", 2, 6, 3, 7),
        ("TextBox 7", "g(s)=√s", 6, 2, 7, 2),
    ]


def test_load_attaches_shapes_to_their_sheet(tmp_path):
    book = xlsx.load(make_file(tmp_path / "boxes.xlsx"))
    data, other = book.sheets
    assert [b[0] for b in _boxes(data)] == ["Group 4", "TextBox 1", "TextBox 7"]  # sorted by anchor
    assert other.shapes == []
    assert [s.name for s in data.shape_anchors[(3, 3)]] == ["TextBox 1"]
    assert "shapes / text boxes" in book.warnings


def test_shapes_follow_inserted_and_deleted_rows(tmp_path):
    book = xlsx.load(make_file(tmp_path / "boxes.xlsx"))
    data = book.sheets[0]
    structure.insert(book, data, "row", 1, 2)
    assert [(b[0], b[2], b[4]) for b in _boxes(data)] == [("Group 4", 4, 5), ("TextBox 1", 5, 7), ("TextBox 7", 8, 9)]
    book.undo.undo()
    before = _boxes(data)
    assert [(b[0], b[2]) for b in before] == [("Group 4", 2), ("TextBox 1", 3), ("TextBox 7", 6)]
    structure.delete(book, data, "row", 6, 2)  # TextBox 7's rows: it stays, squashed at the cut
    assert [(b[0], b[2], b[4]) for b in _boxes(data)][2] == ("TextBox 7", 6, 6)
    structure.delete(book, data, "col", 1, 1)
    assert [(b[0], b[3]) for b in _boxes(data)] == [("Group 4", 5), ("TextBox 1", 2), ("TextBox 7", 1)]
    book.undo.undo()
    book.undo.undo()
    assert _boxes(data) == before
    assert set(data.shape_anchors) == {(2, 6), (3, 3), (6, 2)}


@pytest.mark.asyncio
async def test_marker_status_and_list(tmp_path):
    from textual.widgets import DataTable

    from termse.ui.dialogs import TextBoxesDialog

    app = TermSEApp(make_file(tmp_path / "boxes.xlsx"))
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        lines = screen_text(app).split("\n")
        g = app.grid
        L = g.layout()
        row3 = lines[L.co_h + 1 + L.rows.index(3)]
        _, x, w = next(col for col in L.cols if col[0] == 3)
        assert row3[x + w - 1] == "◥"
        assert row3.count("◥") == 1
        app.message = ""
        g.set_cursor(3, 3)
        app.refresh_status()
        await pilot.pause(0.05)
        status = str(app.query_one("StatusBar").render())
        assert "Text box: 𝐸[𝑥]=𝑃(1+𝑅) / second line" in status

        await pilot.press("alt+f10")
        await pilot.pause(0.1)
        assert isinstance(app.screen, TextBoxesDialog)
        table = app.screen.query_one("#table", DataTable)
        assert table.row_count == 3
        assert table.cursor_row == 1  # the first box at/after the cursor (C3)
        await pilot.press("down")
        await pilot.pause(0.05)
        assert "g(s)=√s" in str(app.screen.query_one("#preview").render())
        await pilot.press("enter")
        await pilot.pause(0.1)
        assert not isinstance(app.screen, TextBoxesDialog)
        assert g.sheet.name == "Data" and g.active == (6, 2)

        # going to a box on another sheet switches to it
        await pilot.press("ctrl+pagedown")
        await pilot.pause(0.05)
        assert g.sheet.name == "Other"
        await pilot.press("alt+f10")
        await pilot.pause(0.1)
        await pilot.press("slash")
        for k in ("g", "r", "o", "u", "p"):
            await pilot.press(k)
        await pilot.pause(0.1)
        assert app.screen.query_one("#table", DataTable).row_count == 1
        await pilot.press("enter", "enter")
        await pilot.pause(0.1)
        assert g.sheet.name == "Data" and g.active == (2, 6)
