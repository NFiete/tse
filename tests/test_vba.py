"""VBA: reading vbaProject.bin, the language, user-defined functions, macros and the UI."""
from __future__ import annotations

import zipfile

import pytest

from termse.io import xlsx
from termse.model.refs import parse_addr
from termse.vba import Host, VBAProject
from termse.vba.project import ModuleSource, decompress, read_project

from .test_ui import _ready
from .vba_helpers import compress, make_xlsm, vba_project


def val(book, a1, sheet=None):
    s = sheet or book.sheets[0]
    return book.get_value(s, *parse_addr(a1))


def load(tmp_path, modules, setup=None, name="m.xlsm"):
    path = make_xlsm(tmp_path / name, modules, setup)
    return xlsx.load(str(path))


def run_fn(code: str, fn: str = "T", *args):
    """Run a VBA Function against a blank workbook and return its result."""
    book = xlsx.new_workbook()
    book.vba = VBAProject([ModuleSource("Module1", "standard", code)])
    assert not book.vba.errors, book.vba.errors
    vba = book.vba
    app = vba._open(book, Host())
    try:
        p, inst = vba.interp.find_proc(fn)
        return vba.interp.run(p, inst, list(args))
    finally:
        app.finish()
        vba._close(app)


class RecordingHost(Host):
    def __init__(self, answers=(), inputs=()):
        self.messages = []
        self.answers = list(answers)
        self.inputs = list(inputs)

    def msgbox(self, prompt, buttons, title):
        self.messages.append((prompt, buttons, title))
        return self.answers.pop(0) if self.answers else 1

    def inputbox(self, prompt, title, default):
        return self.inputs.pop(0) if self.inputs else None


# ---------------------------------------------------------------------- vbaProject.bin


def test_decompress_roundtrip():
    text = ("Sub Main()\r\n    Range(\"A1\").Value = 1\r\nEnd Sub\r\n" * 400).encode()
    assert decompress(compress(text)) == text
    assert decompress(b"\x01") == b""


def test_read_project_modules():
    data = vba_project([("Module1", "standard", "Sub A()\nEnd Sub\n"), ("Class1", "class", "Public X\n"),
                        ("Sheet1", "sheet", ""), ("ThisWorkbook", "workbook", "")])
    mods = {m.name: m for m in read_project(data)}
    assert mods["Module1"].kind == "standard" and mods["Module1"].code.startswith("Sub A()")
    assert mods["Class1"].kind == "class" and "VERSION" not in mods["Class1"].code
    assert mods["Sheet1"].kind == "document" and mods["ThisWorkbook"].kind == "document"
    assert mods["Module1"].attributes["VB_Name"] == "Module1"


def test_macros_kept_when_saving(tmp_path):
    book = load(tmp_path, "Sub A()\nEnd Sub\n")
    with zipfile.ZipFile(tmp_path / "m.xlsm") as z:
        original = z.read("xl/vbaProject.bin")
    out = tmp_path / "out.xlsm"
    xlsx.save(book, str(out))
    with zipfile.ZipFile(out) as z:
        assert z.read("xl/vbaProject.bin") == original
    assert xlsx.load(str(out)).vba.macros()[0].name == "A"


# ---------------------------------------------------------------------- the language


def test_arithmetic_and_strings():
    code = '''
Function T()
    T = (7 \\ 2) & "|" & (-7 Mod 3) & "|" & (2 ^ 10) & "|" & (5 / 2) & "|" & (-2 ^ 2) & "|" & ("10" + 5) _
        & "|" & (True And 5) & "|" & (Not 0) & "|" & CStr(0.1 + 0.2) & "|" & ("abc" Like "a?c")
End Function'''
    assert run_fn(code) == "3|-1|1024|2.5|-4|15|5|-1|0.3|True"


def test_string_functions():
    code = '''
Function T()
    T = UCase(Left("hello", 3)) & InStr("abcabc", "c") & InStr(4, "abcabc", "c") & Mid("abcdef", 2, 3) _
        & Replace("aXbXc", "X", "-") & Split("a,b,c", ",")(2) & Join(Array(1, 2), "+") & Len("four") _
        & Trim("  x  ") & StrReverse("ab") & Format(1234.5, "#,##0.00") & Format(0.25, "0%") _
        & Format(DateSerial(2024, 2, 29), "yyyy-mm-dd") & Chr(65) & Asc("a") & Val("12abc") & Hex(255)
End Function'''
    assert run_fn(code) == "HEL36bcda-b-cc1+24xba1,234.5025%2024-02-29A9712FF"


def test_byref_byval_optional_paramarray():
    code = '''
Sub Bump(ByRef a As Long, ByVal b As Long)
    a = a + 1
    b = b + 1
End Sub
Function Total(ParamArray xs()) As Double
    Dim v
    For Each v In xs
        Total = Total + v
    Next
End Function
Function Opt(Optional x As Variant, Optional y As Long = 5) As String
    Opt = IsMissing(x) & y
End Function
Function T()
    Dim a As Long, b As Long
    a = 1: b = 1
    Bump a, b
    Bump (a), b
    T = a & b & Total(1, 2, 3.5) & Opt() & Opt(1, 2) & Opt(y:=9)
End Function'''
    assert run_fn(code) == "216.5True5False2True9"


def test_control_flow_and_errors():
    code = '''
Function T()
    Dim i As Integer, s As String, n As Long
    For i = 10 To 1 Step -4
        s = s & i
    Next
    Do While n < 3
        n = n + 1
    Loop
    Select Case n
        Case 1, 2: s = s & "low"
        Case 3 To 5: s = s & "mid"
        Case Else: s = s & "high"
    End Select
    For i = 1 To 3
        If i = 2 Then GoTo Skip
        s = s & i
Skip:
    Next
    On Error Resume Next
    n = 1 / 0
    s = s & "e" & Err.Number
    On Error GoTo Handler
    Err.Raise 1234, , "custom"
    s = s & "back"
    T = s
    Exit Function
Handler:
    s = s & "[" & Err.Number & " " & Err.Description & "]"
    Resume Next
End Function'''
    assert run_fn(code) == "1062mid13e11[1234 custom]back"


def test_arrays_types_and_objects():
    code = '''
Type Pt
    X As Double
    Y As Double
End Type
Function T()
    Dim a() As Long, i As Long, p As Pt, q As Pt, m(1 To 2, 1 To 3) As Integer
    ReDim a(1 To 3)
    For i = 1 To 3: a(i) = i * i: Next
    ReDim Preserve a(1 To 4)
    a(4) = 16
    p.X = 3: p.Y = 4
    q = p
    q.X = 0
    m(2, 3) = 7
    Dim d As Object, c As New Collection
    Set d = CreateObject("Scripting.Dictionary")
    d("k") = 1
    d.Add "j", 2
    c.Add "x"
    c.Add "y", "key"
    T = a(4) & UBound(a) & Sqr(p.X ^ 2 + p.Y ^ 2) & q.X & p.X & m(2, 3) & UBound(m, 2) _
        & d.Count & d.Exists("j") & c("key") & c.Count & TypeName(d) & TypeName(a)
End Function'''
    assert run_fn(code) == "164503732Truey2DictionaryLong()"


def test_class_modules():
    book = xlsx.new_workbook()
    book.vba = VBAProject([
        ModuleSource("Counter", "class", '''
Private mCount As Long
Public Label As String
Private Sub Class_Initialize()
    Label = "c"
End Sub
Public Property Get Count() As Long
    Count = mCount
End Property
Public Property Let Count(v As Long)
    mCount = v * 10
End Property
Public Sub Add(Optional n As Long = 1)
    mCount = mCount + n
End Sub
'''),
        ModuleSource("Module1", "standard", '''
Function T()
    Dim a As Counter, b As New Counter
    Set a = New Counter
    a.Add
    a.Add 5
    b.Count = 2
    T = a.Count & b.Count & a.Label & (a Is b) & (TypeOf a Is Counter)
End Function'''),
    ])
    p, inst = book.vba.interp.find_proc("T")
    app = book.vba._open(book, Host())
    assert book.vba.interp.run(p, inst) == "620cFalseTrue"
    book.vba._close(app)


def test_regexp():
    code = '''
Function T()
    Dim re As Object, m
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "(\\d+)-(\\d+)"
    re.Global = True
    Dim s As String
    For Each m In re.Execute("1-2 and 30-40")
        s = s & m.SubMatches(1) & ","
    Next
    T = s & re.Replace("1-2", "$2:$1") & re.Test("x")
End Function'''
    assert run_fn(code) == "2,40,2:1False"


def test_syntax_error_only_breaks_that_procedure(tmp_path):
    book = load(tmp_path, '''
Function Good(x)
    Good = x + 1
End Function

Function Broken(x)
    Broken = = x
End Function
''', lambda wb: (wb.active.__setitem__("A1", "=Good(1)"), wb.active.__setitem__("A2", "=Broken(1)")))
    assert val(book, "A1") == 2
    assert book.vba.errors and "Broken" in book.vba.errors[0]
    assert book.sheets[0].formulas[(2, 1)].unsupported == []


# ---------------------------------------------------------------------- user-defined functions


UDFS = '''
Function Tax(amount, Optional rate = 0.2)
    Tax = amount * rate
End Function

Function SumPos(r As Range) As Double
    Dim c As Range
    For Each c In r
        If c.Value > 0 Then SumPos = SumPos + c.Value
    Next c
End Function

Function Seq(n As Long)
    Dim a(), i As Long
    ReDim a(1 To n, 1 To 1)
    For i = 1 To n
        a(i, 1) = i
    Next
    Seq = a
End Function

Function Fails()
    Fails = 1 / 0
End Function

Function UsesShell()
    UsesShell = Shell("ls")
End Function

Function WhereAmI()
    WhereAmI = Application.Caller.Address
End Function

Function Bigger(r As Range)
    Bigger = Application.WorksheetFunction.Max(r) * 2
End Function

Function TryWrite()
    Range("Z1").Value = 1
    TryWrite = "wrote"
End Function
'''


def _udf_sheet(wb):
    ws = wb.active
    ws["A1"], ws["A2"], ws["A3"] = 100, -5, 7
    ws["B1"] = "=Tax(A1)"
    ws["B2"] = "=SumPos(A1:A3)"
    ws["B3"] = "=Tax(A1, 0.5)+1"
    ws["B4"] = "=Fails()"
    ws["B5"] = "=WhereAmI()"
    ws["B6"] = "=Bigger(A1:A3)"
    ws["B7"] = "=TryWrite()"
    ws["B8"] = "=UsesShell()"


def test_udfs_calculate_and_recalculate(tmp_path):
    book = load(tmp_path, UDFS, _udf_sheet)
    s = book.sheets[0]
    assert val(book, "B1") == 20
    assert val(book, "B2") == 107
    assert val(book, "B3") == 51
    assert val(book, "B4").code == "#VALUE!"
    assert val(book, "B5") == "$B$5"
    assert val(book, "B6") == 200
    assert val(book, "B7").code == "#VALUE!"  # functions in formulas can't change cells
    assert val(book, "Z1") is None
    assert s.formulas[(1, 2)].unsupported == []
    book.set_input(s, 1, 1, "200")
    assert val(book, "B1") == 40 and val(book, "B2") == 207


def test_udf_using_unsupported_feature_keeps_cached_value(tmp_path):
    path = make_xlsm(tmp_path / "m.xlsm", UDFS, _udf_sheet)
    # give B8 a cached value, as Excel would have saved it
    with zipfile.ZipFile(path) as z:
        items = {n: z.read(n) for n in z.namelist()}
    sheet = items["xl/worksheets/sheet1.xml"]
    sheet = sheet.replace(b"<f>UsesShell()</f><v></v>", b"<f>UsesShell()</f><v>42</v>")
    if b"<v>42</v>" not in sheet:
        sheet = sheet.replace(b"<f>UsesShell()</f>", b"<f>UsesShell()</f><v>42</v>")
    items["xl/worksheets/sheet1.xml"] = sheet
    with zipfile.ZipFile(path, "w") as z:
        for n, d in items.items():
            z.writestr(n, d)
    book = xlsx.load(str(path))
    assert val(book, "B8") == 42
    book.recalc_all()
    assert val(book, "B8") == 42
    assert (8, 2) in book.sheets[0].stale


def test_udf_array_result_spills(tmp_path):
    book = load(tmp_path, UDFS, lambda wb: wb.active.__setitem__("C1", "=Seq(3)"))
    s = book.sheets[0]
    book.set_input(s, 1, 3, "=Seq(3)")
    assert [val(book, a) for a in ("C1", "C2", "C3")] == [1, 2, 3]


def test_volatile_udf(tmp_path):
    code = '''
Function Stamp()
    Application.Volatile
    Stamp = 1
End Function'''
    book = load(tmp_path, code, lambda wb: wb.active.__setitem__("A1", "=Stamp()"))
    assert book.sheets[0].formulas[(1, 1)].volatile


# ---------------------------------------------------------------------- macros


def run(book, name, host=None, sheet=None, **kw):
    res = book.vba.run_macro(name, book, host or RecordingHost(), sheet or book.sheets[0], **kw)
    return res


def test_macro_writes_and_undoes_as_one_step(tmp_path):
    code = '''
Sub Fill()
    Dim i As Long
    For i = 1 To 5
        Cells(i, 1).Value = i * 10
    Next i
    Range("B1").Formula = "=SUM(A1:A5)"
    Range("C1").Value = Range("B1").Value * 2
    Range("A1:A5").Font.Bold = True
    Range("A1:A5").Interior.Color = RGB(255, 0, 0)
    Range("D1:E2").Value = "x"
    Range("F1").Select
End Sub'''
    book = load(tmp_path, code)
    s = book.sheets[0]
    res = run(book, "Fill")
    assert res.ok, res.error
    assert [val(book, f"A{i}") for i in range(1, 6)] == [10, 20, 30, 40, 50]
    assert val(book, "B1") == 150 and val(book, "C1") == 300
    assert s.ws["A1"].font.b and s.ws["A1"].fill.fgColor.rgb.endswith("FF0000")
    assert val(book, "E2") == "x"
    assert res.active == (1, 6)
    assert book.undo.top().label == "Run macro Fill"
    book.do_undo()
    assert val(book, "A1") is None and val(book, "B1") is None and not s.ws["A1"].font.b


def test_macro_runtime_error_reports_where(tmp_path):
    code = '''Sub Bad()
    Range("A1").Value = 1
    Dim x As Integer
    x = "abc"
End Sub'''
    book = load(tmp_path, code)
    res = run(book, "Bad")
    assert not res.ok
    assert res.error == "Run-time error '13': Type mismatch"
    assert res.where == ("Module1", "Bad", 4)
    assert val(book, "A1") == 1  # changes before the error are kept, like Excel


def test_range_navigation(tmp_path):
    code = '''
Sub Nav()
    Dim last As Long
    last = Cells(Rows.Count, 1).End(xlUp).Row
    Range("D1").Value = last
    Range("D2").Value = Range("A1").End(xlDown).Address
    Range("D3").Value = Range("A1").CurrentRegion.Address(False, False)
    Range("D4").Value = Range("A1").Offset(2, 1).Address
    Range("D5").Value = Range("A1").Resize(2, 3).Address
    Range("D6").Value = ActiveSheet.UsedRange.Rows.Count
    Range("D7").Value = Range("A1:B3").Cells(2, 2).Value
    Range("D8").Value = Range("A1:B3").Rows.Count & "x" & Range("A1:B3").Columns.Count
    Range("D9").Value = Range("A1:B3").Count
    Dim c As Range, s As Double
    For Each c In Range("A1:A3")
        s = s + c.Value
    Next
    Range("D10").Value = s
    Range("D11").Value = Application.WorksheetFunction.Sum(Range("A1:B3"))
    Range("D12").Value = IsError(Application.Match(99, Range("A1:A3"), 0))
    Range("D13").Value = Evaluate("SUM(A1:A3)*2") + [A1]
End Sub'''

    def setup(wb):
        ws = wb.active
        for i, (a, b) in enumerate([(1, 2), (3, 4), (5, 6)], 1):
            ws.cell(i, 1, a)
            ws.cell(i, 2, b)

    book = load(tmp_path, code, setup)
    res = run(book, "Nav")
    assert res.ok, res.error
    got = [val(book, f"D{i}") for i in range(1, 14)]
    # UsedRange already includes D1:D5
    assert got == [3, "$A$3", "A1:B3", "$B$3", "$A$1:$C$2", 5, 4, "3x2", 6, 9, 21, True, 19]


def test_value_arrays_and_r1c1(tmp_path):
    code = '''
Sub Arr()
    Dim v
    v = Range("A1:B2").Value
    Range("D1").Value = UBound(v, 1) & UBound(v, 2) & v(2, 1)
    Range("A5:B6").Value = v
    Dim w(1 To 2, 1 To 2)
    w(1, 1) = "p": w(2, 2) = 9
    Range("C5:D6").Value = w
    Range("A8:C8").Value = Array(7, 8, 9)
    Range("E1:E3").FormulaR1C1 = "=RC[-4]*2"
    Range("F1").Formula = "=A1+1"
    Range("F1:F2").FillDown
End Sub'''

    def setup(wb):
        ws = wb.active
        ws["A1"], ws["B1"], ws["A2"], ws["B2"] = 1, 2, 3, 4

    book = load(tmp_path, code, setup)
    s = book.sheets[0]
    res = run(book, "Arr")
    assert res.ok, res.error
    assert val(book, "D1") == 223  # Range.Value = "223" stores a number, as typing it would
    assert [val(book, a) for a in ("A5", "B5", "A6", "B6")] == [1, 2, 3, 4]
    assert val(book, "C5") == "p" and val(book, "D6") == 9 and val(book, "D5") is None
    assert [val(book, a) for a in ("A8", "B8", "C8")] == [7, 8, 9]
    assert s.input_text(2, 5) == "=A2*2" and val(book, "E2") == 6
    assert s.input_text(2, 6) == "=A2+1"


def test_rows_sheets_copy_find_sort(tmp_path):
    code = '''
Sub Struct()
    Rows(1).Insert
    Range("A1").Value = "Name"
    Range("B1").Value = "Score"
    Range("A1:B4").Sort Key1:=Range("B1"), Order1:=xlDescending, Header:=xlYes
    Dim f As Range
    Set f = Range("A:A").Find("bob")
    Range("D1").Value = f.Address
    Range("A1:B4").Copy Destination:=Worksheets.Add(After:=Worksheets(1)).Range("A1")
    ActiveSheet.Name = "Copy"
    Worksheets("Sheet").Activate
    Columns("C").Delete
End Sub'''

    def setup(wb):
        ws = wb.active
        ws.title = "Sheet"
        for i, (n, v) in enumerate([("amy", 5), ("bob", 9), ("cat", 1)], 1):
            ws.cell(i, 1, n)
            ws.cell(i, 2, v)
        ws["C1"] = "gone"

    book = load(tmp_path, code, setup)
    res = run(book, "Struct")
    assert res.ok, res.error
    s = book.sheets[0]
    assert [val(book, f"A{i}") for i in range(1, 5)] == ["Name", "bob", "amy", "cat"]
    assert val(book, "C1") == "$A$2"  # D1 moved left when column C was deleted
    copy = book.sheet_by_name("Copy")
    assert copy is not None and book.sheets.index(copy) == 1
    assert val(book, "A2", copy) == "bob" and val(book, "B4", copy) == 1
    assert res.sheet is s


def test_msgbox_inputbox_and_debug(tmp_path):
    code = '''
Sub Ask()
    Dim name As String, r As VbMsgBoxResult
    name = InputBox("Your name?", "Hi", "x")
    r = MsgBox("Hello " & name, vbYesNo + vbQuestion, "Greeting")
    If r = vbYes Then Range("A1").Value = name Else Range("A1").Value = "no"
    Debug.Print "answer"; r
End Sub'''
    book = load(tmp_path, code)
    host = RecordingHost(answers=[6], inputs=["Ann"])
    res = run(book, "Ask", host)
    assert res.ok, res.error
    assert host.messages == [("Hello Ann", 36, "Greeting")]
    assert val(book, "A1") == "Ann"
    assert res.debug == ["answer 6 "]


def test_document_modules_and_events_not_listed(tmp_path):
    modules = [
        ("Sheet1", "sheet", '''
Private Sub Worksheet_Change(ByVal Target As Range)
End Sub
Public Sub Mark()
    Range("A1").Value = Me.Name
End Sub'''),
        ("ThisWorkbook", "workbook", '''
Private Sub Workbook_Open()
End Sub'''),
        ("Module1", "standard", '''
Sub Go()
    Sheet1.Range("B1").Value = ThisWorkbook.Worksheets.Count
    Sheet1.Mark
End Sub'''),
    ]

    def setup(wb):
        wb.active.title = "Data"
        wb.create_sheet("Other")

    book = load(tmp_path, modules, setup)
    assert [m.name for m in book.vba.macros()] == ["Sheet1.Mark", "Go"]
    res = run(book, "Go", sheet=book.sheets[1])
    assert res.ok, res.error
    data = book.sheets[0]
    assert val(book, "B1", data) == 2 and val(book, "A1", data) == "Data"
    assert val(book, "A1", book.sheets[1]) is None


def test_cancel_stops_a_runaway_macro(tmp_path):
    book = load(tmp_path, "Sub Forever()\n    Do\n        Range(\"A1\").Value = 1\n    Loop\nEnd Sub\n")

    class Stopper(Host):
        n = 0

        @property
        def cancelled(self):
            self.n += 1
            return self.n > 3

    res = run(book, "Forever", Stopper())
    assert res.cancelled and not res.ok
    assert val(book, "A1") == 1


def test_unsupported_things_say_so(tmp_path):
    book = load(tmp_path, 'Sub S()\n    Shell "rm -rf /"\nEnd Sub\nSub K()\n    Kill "x.txt"\nEnd Sub\n')
    assert "isn't supported" in run(book, "S").error
    assert "isn't supported" in run(book, "K").error


# ---------------------------------------------------------------------- UI


@pytest.mark.asyncio
async def test_ui_run_macro_with_msgbox(tmp_path):
    from termse.ui.app import TermSEApp
    from termse.ui.macros import MacroDialog, MsgBoxDialog

    code = '''
Sub Hello()
    Range("A1").Value = "hi"
    If MsgBox("Continue?", vbYesNo) = vbYes Then Range("A2").Value = "yes"
End Sub'''
    path = make_xlsm(tmp_path / "ui.xlsm", code)
    app = TermSEApp(str(path))
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        await pilot.press("alt+f8")
        await pilot.pause(0.1)
        assert isinstance(app.screen, MacroDialog)
        await pilot.press("enter")
        for _ in range(100):
            await pilot.pause(0.02)
            if isinstance(app.screen, MsgBoxDialog):
                break
        assert isinstance(app.screen, MsgBoxDialog)
        await pilot.press("y")
        for _ in range(100):
            await pilot.pause(0.02)
            if not app.macro_running:
                break
        await pilot.pause(0.05)
        assert app.book.get_value(app.grid.sheet, 2, 1) == "yes"
        assert "Ran macro Hello" in app.message
        await pilot.press("ctrl+z")
        await pilot.pause(0.05)
        assert app.book.get_value(app.grid.sheet, 1, 1) is None


@pytest.mark.asyncio
async def test_ui_escape_stops_macro(tmp_path):
    from termse.ui.app import TermSEApp

    path = make_xlsm(tmp_path / "loop.xlsm", "Sub Spin()\n    Do\n    Loop\nEnd Sub\n")
    app = TermSEApp(str(path))
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        app.run_macro("Spin")
        await pilot.pause(0.2)
        assert app.macro_running
        await pilot.press("escape")
        for _ in range(100):
            await pilot.pause(0.02)
            if not app.macro_running:
                break
        assert not app.macro_running
        assert "Stopped macro Spin" in app.message
