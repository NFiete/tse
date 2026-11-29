"""The Excel object model for VBA: Application, Workbook, Worksheets, Range... on top of tse's
Workbook model. Cell writes go through book transactions, so a macro run is one undo step."""
from __future__ import annotations

import bisect
import datetime as dt
import re
import time
from copy import copy

from ..formula import evaluator as ev
from ..formula.errors import ERROR_CODES, ExcelError, Unsupported
from ..formula.parser import FormulaSyntaxError, REFT, parse, rewrite_tokens, translate
from ..formula.registry import FUNCTIONS
from ..formula.values import MISSING as XL_MISSING, Array, FuncValue, RefValue
from ..model.refs import MAX_COL, MAX_ROW, Rect, col_index, col_letter, quote_sheet
from .errors import VBARuntimeError, VBAUnsupported
from .objects import VObject, call_bound
from .values import (
    EMPTY, MISSING, NOTHING, NULL, VBAArray, VDate, VErr, is_numeric, serial_to_datetime, to_bool, to_float,
    to_int, to_str,
)

ERR_NUMBERS = {"#NULL!": 2000, "#DIV/0!": 2007, "#VALUE!": 2015, "#REF!": 2023, "#NAME?": 2029, "#NUM!": 2036,
               "#N/A": 2042, "#GETTING_DATA": 2043, "#SPILL!": 2045, "#CONNECT!": 2046, "#BLOCKED!": 2047,
               "#UNKNOWN!": 2048, "#FIELD!": 2049, "#CALC!": 2050}
ERR_CODES = {v: k for k, v in ERR_NUMBERS.items()}

XL_CONSTANTS = {
    "xlup": -4162, "xldown": -4121, "xltoleft": -4159, "xltoright": -4161,
    "xlshiftup": -4162, "xlshiftdown": -4121, "xlshifttoleft": -4159, "xlshifttoright": -4161,
    "xlnone": -4142, "xlautomatic": -4105, "xlsolid": 1, "xlgeneral": 1, "xlleft": -4131, "xlright": -4152,
    "xlcenter": -4108, "xljustify": -4130, "xldistributed": -4117, "xlcenteracrossselection": 7, "xlfill": 5,
    "xltop": -4160, "xlbottom": -4107, "xlyes": 1, "xlno": 2, "xlguess": 0, "xlascending": 1,
    "xldescending": 2, "xlvalues": -4163, "xlformulas": -4123, "xlcomments": -4144, "xlpart": 2, "xlwhole": 1,
    "xlbyrows": 1, "xlbycolumns": 2, "xlnext": 1, "xlprevious": 2,
    "xlpasteall": -4104, "xlpastevalues": -4163, "xlpasteformats": -4122, "xlpasteformulas": -4123,
    "xlpastevaluesandnumberformats": 12, "xlpasteformulasandnumberformats": 11, "xlpastecolumnwidths": 8,
    "xlpastespecialoperationnone": -4142, "xlpasteallexceptborders": 7,
    "xlcalculationmanual": -4135, "xlcalculationautomatic": -4105, "xlcalculationsemiautomatic": 2,
    "xlerrdiv0": 2007, "xlerrna": 2042, "xlerrname": 2029, "xlerrnull": 2000, "xlerrnum": 2036,
    "xlerrref": 2023, "xlerrvalue": 2015, "xlerrspill": 2045, "xlerrcalc": 2050,
    "xla1": 1, "xlr1c1": -4150,
    "xlcelltypelastcell": 11, "xlcelltypeconstants": 2, "xlcelltypeformulas": -4123, "xlcelltypeblanks": 4,
    "xlcelltypevisible": 12, "xlcelltypecomments": -4144, "xlnumbers": 1, "xltextvalues": 2, "xllogical": 4,
    "xlerrors": 16, "xllastcell": 11,
    "xlsheetvisible": -1, "xlsheethidden": 0, "xlsheetveryhidden": 2, "xlworksheet": -4167,
    "xlcontinuous": 1, "xldash": -4115, "xldot": -4118, "xldouble": -4119, "xllinestylenone": -4142,
    "xlthin": 2, "xlmedium": -4138, "xlthick": 4, "xlhairline": 1,
    "xledgebottom": 9, "xledgetop": 8, "xledgeleft": 7, "xledgeright": 10, "xlinsidevertical": 11,
    "xlinsidehorizontal": 12, "xldiagonaldown": 5, "xldiagonalup": 6,
    "xlthemecolordark1": 1, "xlthemecolorlight1": 2, "xlthemecolordark2": 3, "xlthemecolorlight2": 4,
    "xlthemecoloraccent1": 5, "xlthemecoloraccent2": 6, "xlthemecoloraccent3": 7, "xlthemecoloraccent4": 8,
    "xlthemecoloraccent5": 9, "xlthemecoloraccent6": 10,
    "xlunderlinestylesingle": 2, "xlunderlinestyledouble": -4119, "xlunderlinestylenone": -4142,
    "xlfilldefault": 0, "xlfillcopy": 1, "xlfillseries": 2, "xlfillformats": 3, "xlfillvalues": 4,
    "xltoptobottom": 1, "xllefttoright": 2, "xlsortonvalues": 0, "xlsortnormal": 0, "xlpinyin": 1,
    "xlsorttextasnumbers": 1, "xlcaseinsensitive": 0,
    "xlwbatworksheet": -4167, "xlopenxmlworkbookmacroenabled": 52, "xlopenxmlworkbook": 51, "xlcsv": 6,
    "xlexcel8": 56, "xlcontext": -5002, "xldefault": -4143, "xlwait": 2, "xlnorthwestarrow": 1, "xlibeam": 3,
    "xlmaximized": -4137, "xlminimized": -4140, "xlnormal": -4143, "xlfiltervalues": 7, "xland": 1, "xlor": 2,
    "xlcellvalue": 1, "xlexpression": 2, "xlbetween": 1, "xlequal": 3, "xlgreater": 5, "xlless": 6,
    "xlgreaterequal": 7, "xllessequal": 8, "xlnotequal": 4, "xlnotbetween": 2,
    "xlvalidatelist": 3, "xlvalidalertstop": 1, "xlpatternsolid": 1, "xlpatternnone": -4142,
    "xlprinterdefault": -4143, "xlportrait": 1, "xllandscape": 2, "xlmanual": -4135,
    "xlinsideall": 13, "xlrowfield": 1, "xlcolumnfield": 2, "xldatafield": 4, "xlsum": -4157, "xlcount": -4112,
    "xlaverage": -4106, "xlmax": -4136, "xlmin": -4139, "xlformatfromleftorabove": 0,
    "xlformatfromrightorbelow": 1, "xlrows": 1, "xlcolumns": 2, "xlchart": -4109,
}

# Excel's default 56-colour palette (ColorIndex 1..56) as RGB hex.
PALETTE = [
    "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF", "800000", "008000", "000080",
    "808000", "800080", "008080", "C0C0C0", "808080", "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080",
    "0066CC", "CCCCFF", "000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF", "00CCFF",
    "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99", "3366FF", "33CCCC", "99CC00", "FFCC00",
    "FF9900", "FF6600", "666699", "969696", "003366", "339966", "003300", "333300", "993300", "993366", "333399",
    "333333",
]


def bgr_to_hex(v) -> str:
    n = to_int(v) & 0xFFFFFF
    r, g, b = n & 0xFF, (n >> 8) & 0xFF, (n >> 16) & 0xFF
    return f"{r:02X}{g:02X}{b:02X}"


def hex_to_bgr(h: str | None) -> int:
    if not h or not isinstance(h, str):
        return 0
    h = h[-6:]
    try:
        r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    except ValueError:
        return 0
    return r + g * 256 + b * 65536


def _color_hex(color) -> str | None:
    if color is None:
        return None
    rgb = getattr(color, "rgb", None)
    if isinstance(rgb, str) and getattr(color, "type", "rgb") == "rgb":
        return rgb[-6:]
    return None


class Sink(VObject):
    """Stands in for formatting objects tse doesn't model (Borders, PageSetup, Shapes...):
    accepts any property assignment and reads as 0 / an empty collection."""

    vba_typename = "Object"

    def __init__(self, name: str = "Object"):
        self.vba_typename = name

    def vba_get(self, name, args, kwargs):
        if name.lower() == "count":
            return 0
        return Sink(name)

    def vba_let(self, name, args, kwargs, value, is_set=False):
        return None

    def vba_default_get(self, args, kwargs):
        return 0 if not args else Sink()

    def vba_default_let(self, args, kwargs, value):
        return None

    def vba_iter(self):
        return iter(())


class XLObject(VObject):
    """Base for Excel objects: members tse doesn't implement are reported as unsupported."""

    def vba_get(self, name, args, kwargs):
        if getattr(self, "g_" + name.lower(), None) is None:
            raise VBAUnsupported(f"{self.vba_typename}.{name}")
        return super().vba_get(name, args, kwargs)

    def vba_let(self, name, args, kwargs, value, is_set=False):
        low = name.lower()
        if getattr(self, "s_" + low, None) is None and getattr(self, "g_" + low, None) is None:
            raise VBAUnsupported(f"{self.vba_typename}.{name}")
        super().vba_let(name, args, kwargs, value, is_set)


def _excel_to_vba_serial(x: float, epoch1904: bool) -> float:
    if epoch1904:
        return x + 1462
    return x + 1 if 0 < x < 60 else x


def _vba_to_datetime(d: float) -> dt.datetime:
    return serial_to_datetime(d)


# ---------------------------------------------------------------------- the session


class Application(XLObject):
    vba_typename = "Application"

    def __init__(self, interp, book, host=None, sheet=None, selection: Rect | None = None, active=None,
                 caller=None, label: str = "Run macro"):
        self.it = interp
        self.book = book
        self.host = host
        self.caller = caller  # (sheet, r, c) of the formula calling a UDF
        self.in_udf = caller is not None
        self.label = label
        sheet = sheet or (caller[0] if caller else book.sheets[0])
        self.active_sheet = sheet
        r, c = active or ((caller[1], caller[2]) if caller else (1, 1))
        self.selections: dict = {sheet: ([selection or Rect(r, c, r, c)], (r, c))}
        self.pending: set = set()
        self._tx = None
        self.undo_mark = book.undo.current
        self.clipboard = None
        self.props = {"screenupdating": True, "enableevents": True, "displayalerts": True,
                      "calculation": -4105, "statusbar": False, "cursor": -4143, "cutcopymode": False,
                      "enablecancelkey": 1, "interactive": True, "displaystatusbar": True,
                      "asktoupdatelinks": True, "iteration": False, "maxiterations": 100, "maxchange": 0.001,
                      "displayformulabar": True, "windowstate": -4137, "caption": "Microsoft Excel",
                      "enableanimations": True, "printcommunication": True, "displaypagebreaks": False}
        self.layout_changed = False
        self.wrote = False
        self._wsobjs: dict = {}
        self._wbobj = None
        self._index: dict = {}  # sheet -> (by column, by row) sorted lists of filled positions
        self._last_find = None
        self.status_text = None

    # ------------------------------------------------------------ transactions
    def begin(self):
        if self.in_udf:
            raise VBARuntimeError(1004, "A function used in a formula can't change cells or sheets")
        if self._tx is None:
            sheet = self.active_sheet
            rects, act = self.selections.get(sheet, ([Rect(1, 1, 1, 1)], (1, 1)))
            self._tx = self.book.transaction(self.label, (sheet.name, Rect(act[0], act[1], act[0], act[1])))
            self._tx.__enter__()

    def commit(self):
        """Close the open transaction (before structural changes, and at the end)."""
        if self._tx is not None:
            tx, self._tx = self._tx, None
            tx.__exit__(None, None, None)
            self.pending.clear()

    def finish(self):
        self.commit()
        if self.wrote:
            try:
                self.book.undo.squash(self.undo_mark, self.label)
            except Exception:  # noqa: BLE001  (an undo tree cleared by a sheet deletion)
                pass

    def flush(self):
        """Recalculate after writes so the macro reads up-to-date formula results."""
        if self.pending:
            changed, self.pending = self.pending, set()
            self.book.recalc(changed)

    def touched(self, sheet, r, c, filled: bool | None = None):
        self.pending.add((sheet, r, c))
        self.wrote = True
        idx = self._index.get(sheet)
        if idx is not None:
            if filled is None:
                cell = sheet.ws._cells.get((r, c))
                filled = cell is not None and cell._value is not None
            for d, key, pos in ((idx[0], c, r), (idx[1], r, c)):
                lst = d.setdefault(key, [])
                i = bisect.bisect_left(lst, pos)
                present = i < len(lst) and lst[i] == pos
                if filled and not present:
                    lst.insert(i, pos)
                elif not filled and present:
                    del lst[i]

    def structure_changed(self):
        self._index.clear()
        self.layout_changed = True
        self.wrote = True

    # ------------------------------------------------------------ values
    def to_vba(self, v, sheet, r, c, value2: bool = False):
        if v is None:
            return EMPTY
        if isinstance(v, ExcelError):
            return VErr(ERR_NUMBERS.get(v.code, 2015))
        if isinstance(v, bool) or isinstance(v, str):
            return v
        if isinstance(v, (int, float)):
            if not value2 and sheet is not None and sheet._is_date_fmt(sheet.ws._cells.get((r, c))):
                return VDate(_excel_to_vba_serial(float(v), self.book.epoch1904))
            if isinstance(v, float) and v.is_integer() and abs(v) < 2 ** 31:
                return float(v)
            return v
        return to_str(v)

    def cell_value(self, sheet, r, c, value2: bool = False):
        self.flush()
        return self.to_vba(self.book.get_value(sheet, r, c), sheet, r, c, value2)

    def write_value(self, sheet, r, c, v, formula: str | None = None):
        """Store a VBA value in a cell the way assigning Range.Value does."""
        from ..model.inputparse import parse_input

        self.begin()
        book = self.book
        if isinstance(v, VObject):
            v = self.it.scalar(v)
        if formula is not None:
            v = formula
        if v is EMPTY or v is NULL or v is MISSING:
            book.set_raw(sheet, r, c, None)
            self.touched(sheet, r, c, False)
            return
        t = type(v)
        if t is str:
            if v == "":
                book.set_raw(sheet, r, c, None)
                self.touched(sheet, r, c, False)
                return
            if sheet.number_format(r, c) == "@" and not v.startswith("="):
                book.set_raw(sheet, r, c, v, "s")
            else:
                try:
                    book._apply_parsed(sheet, r, c, parse_input(v, book.epoch1904))
                except (FormulaSyntaxError, Unsupported) as e:
                    raise VBARuntimeError(1004, f"Application-defined or object-defined error ({e})") from None
            self.touched(sheet, r, c, True)
            return
        if t is VDate:
            d = _vba_to_datetime(v)
            frac = float(v) - int(float(v))
            only_time = 0 <= float(v) < 1
            book.set_raw(sheet, r, c, d.time() if only_time else d)
            if sheet.number_format(r, c) in ("General", "", None):
                fmt = "h:mm:ss AM/PM" if only_time else ("m/d/yyyy h:mm" if frac else "m/d/yyyy")
                book.set_style(sheet, r, c, number_format=fmt)
            self.touched(sheet, r, c, True)
            return
        if t is bool or t is int or t is float:
            if t is float and (v != v or v in (float("inf"), float("-inf"))):
                raise VBARuntimeError(6)
            book.set_raw(sheet, r, c, v)
            self.touched(sheet, r, c, True)
            return
        if t is VErr:
            book.set_raw(sheet, r, c, ERR_CODES.get(v.number, "#VALUE!"), "e")
            self.touched(sheet, r, c, True)
            return
        if isinstance(v, VBAArray):
            raise VBARuntimeError(13)
        raise VBARuntimeError(13)

    def to_formula(self, v):
        """A VBA value as an argument for a worksheet function."""
        if isinstance(v, RangeObj):
            a = v.rects[0]
            return RefValue(v.sheet, a.r1, a.c1, a.r2, a.c2)
        if isinstance(v, VBAArray):
            rows = v.rows()
            return Array([[self.to_formula(x) for x in row] for row in rows])
        if isinstance(v, VObject):
            return self.to_formula(self.it.scalar(v))
        if v is MISSING:
            return XL_MISSING
        if v is EMPTY:
            return None
        if isinstance(v, VDate):
            x = float(v)
            if self.book.epoch1904:
                return x - 1462
            return x - 1 if 0 < x < 61 else x
        if isinstance(v, VErr):
            return ERROR_CODES.get(ERR_CODES.get(v.number, "#VALUE!"))
        if v is NOTHING or v is NULL:
            raise VBARuntimeError(13)
        return v

    def from_formula(self, v, wsf_name: str | None = None):
        """A worksheet-function result as a VBA value. wsf_name: raise the error WorksheetFunction
        does instead of returning an error value."""
        if isinstance(v, RefValue):
            return RangeObj(self, v.sheet, [Rect(v.r1, v.c1, v.r2, v.c2)])
        if isinstance(v, Array):
            rows = [[self.from_formula(x, wsf_name) if not isinstance(x, ExcelError) else
                     VErr(ERR_NUMBERS.get(x.code, 2015)) for x in row] for row in v.rows]
            if len(rows) == 1:
                return VBAArray.from_list(rows[0], 1)
            return VBAArray.from_rows(rows, 1)
        if isinstance(v, ExcelError):
            if wsf_name is not None:
                raise VBARuntimeError(1004, f"Unable to get the {wsf_name} property of the WorksheetFunction class")
            return VErr(ERR_NUMBERS.get(v.code, 2015))
        if v is None or v is XL_MISSING:
            return EMPTY
        if isinstance(v, FuncValue):
            return VErr(2029)
        return v

    def worksheet_function(self, name: str, args: list, kwargs: dict, raise_errors: bool):
        up = name.upper()
        spec = FUNCTIONS.get(up) or FUNCTIONS.get(up.replace("_", "."))
        if spec is None:
            raise VBAUnsupported(f"WorksheetFunction.{name}")
        if kwargs:
            raise VBARuntimeError(446, "Worksheet functions don't take named arguments")
        while args and args[-1] is MISSING:
            args = args[:-1]
        self.flush()
        xargs = [self.to_formula(a) for a in args]
        sheet, r, c = self.caller if self.caller else (self.active_sheet, *self.active_cell())
        ctx = ev.Ctx(self.book, sheet, r, c)
        try:
            res = ev.call_function(ctx, FuncValue(up, spec), xargs)
        except Unsupported:
            raise VBAUnsupported(f"WorksheetFunction.{name}") from None
        if isinstance(res, RefValue) and not res.is_cell and not raise_errors:
            return self.from_formula(res, None)
        if isinstance(res, RefValue) and res.is_cell and up not in ("INDEX", "OFFSET", "INDIRECT", "XLOOKUP"):
            res = self.book.get_value(res.sheet, res.r1, res.c1)
        return self.from_formula(res, name if raise_errors else None)

    def evaluate(self, text: str):
        s = to_str(text).strip()
        if not s.startswith("="):
            s = "=" + s
        try:
            from ..formula.parser import normalize

            ast = parse(normalize(s))
        except (FormulaSyntaxError, Unsupported):
            return VErr(2029)
        self.flush()
        sheet, r, c = self.caller if self.caller else (self.active_sheet, *self.active_cell())
        ctx = ev.Ctx(self.book, sheet, r, c)
        try:
            res = ev.evaluate(ast, ctx)
        except Unsupported:
            raise VBAUnsupported(f"Evaluate(\"{text}\")") from None
        except Exception:  # noqa: BLE001
            return VErr(2015)
        if isinstance(res, RefValue):
            return RangeObj(self, res.sheet, [Rect(res.r1, res.c1, res.r2, res.c2)])
        if isinstance(res, RangeObj):
            return res
        return self.from_formula(ev.finalize(ctx, res) if not isinstance(res, Array) else res)

    # ------------------------------------------------------------ references
    def ws_obj(self, sheet) -> "WorksheetObj":
        o = self._wsobjs.get(sheet)
        if o is None:
            o = self._wsobjs[sheet] = WorksheetObj(self, sheet)
        return o

    def wb_obj(self) -> "WorkbookObj":
        if self._wbobj is None:
            self._wbobj = WorkbookObj(self)
        return self._wbobj

    def active_cell(self):
        return self.selections.get(self.active_sheet, (None, (1, 1)))[1]

    def parse_ref(self, text: str, sheet) -> "RangeObj":
        """Range("A1:B2"), Range("Sheet2!A1"), Range("MyName"), Range("A1,C3:D4")."""
        s = to_str(text).strip()
        parts = _split_union(s)
        rects = []
        target = None
        for p in parts:
            sh, rect = self._parse_one(p.strip(), sheet)
            if target is None:
                target = sh
            elif sh is not target:
                raise VBARuntimeError(1004, "Method 'Range' of object '_Worksheet' failed")
            rects.append(rect)
        return RangeObj(self, target, rects)

    def _parse_one(self, s: str, sheet):
        try:
            ast = parse("=" + s)
        except (FormulaSyntaxError, Unsupported):
            raise VBARuntimeError(1004, f"Method 'Range' of object '_Worksheet' failed ({s})") from None
        ctx = ev.Ctx(self.book, sheet, 1, 1)
        try:
            res = ev.evaluate(ast, ctx)
        except Exception:  # noqa: BLE001
            res = None
        if isinstance(res, RefValue):
            return res.sheet, Rect(res.r1, res.c1, min(res.r2, MAX_ROW), min(res.c2, MAX_COL))
        raise VBARuntimeError(1004, f"Method 'Range' of object '_Worksheet' failed ({s})")

    def range_of(self, sheet, cell1, cell2=None) -> "RangeObj":
        if isinstance(cell1, str) and cell2 is None:
            return self.parse_ref(cell1, sheet)
        a = cell1 if isinstance(cell1, RangeObj) else self.parse_ref(to_str(self.it.scalar(cell1)), sheet)
        if cell2 is None or cell2 is MISSING:
            return a
        b = cell2 if isinstance(cell2, RangeObj) else self.parse_ref(to_str(self.it.scalar(cell2)), a.sheet)
        ra, rb = a.bounds(), b.bounds()
        return RangeObj(self, a.sheet, [Rect(min(ra.r1, rb.r1), min(ra.c1, rb.c1), max(ra.r2, rb.r2),
                                             max(ra.c2, rb.c2))])

    def index(self, sheet):
        idx = self._index.get(sheet)
        if idx is None:
            by_col: dict = {}
            by_row: dict = {}
            for (r, c), cell in sheet.ws._cells.items():
                if cell._value is not None:
                    by_col.setdefault(c, []).append(r)
                    by_row.setdefault(r, []).append(c)
            for r, c, _ in sheet.spill.cells_in(1, 1, MAX_ROW, MAX_COL) if sheet.spill.anchors else ():
                by_col.setdefault(c, []).append(r)
                by_row.setdefault(r, []).append(c)
            for d in (by_col, by_row):
                for k in d:
                    d[k] = sorted(set(d[k]))
            idx = self._index[sheet] = (by_col, by_row)
        return idx

    # ------------------------------------------------------------ members
    def g_application(self):
        return self

    def g_parent(self):
        return self

    def g_activesheet(self):
        return self.ws_obj(self.active_sheet)

    def g_activeworkbook(self):
        return self.wb_obj()

    g_thisworkbook = g_activeworkbook

    def g_workbooks(self):
        return WorkbooksColl(self)

    def g_worksheets(self, index=None):
        coll = SheetsColl(self)
        return coll if index is None else coll.g_item(index)

    g_sheets = g_worksheets

    def g_activecell(self):
        r, c = self.active_cell()
        return RangeObj(self, self.active_sheet, [Rect(r, c, r, c)])

    def g_selection(self):
        rects, _ = self.selections.get(self.active_sheet, ([Rect(1, 1, 1, 1)], (1, 1)))
        return RangeObj(self, self.active_sheet, list(rects))

    def g_range(self, cell1, cell2=None):
        return self.ws_obj(self.active_sheet).g_range(cell1, cell2)

    def g_cells(self, rowindex=None, columnindex=None):
        return self.ws_obj(self.active_sheet).g_cells(rowindex, columnindex)

    def g_rows(self, index=None):
        return self.ws_obj(self.active_sheet).g_rows(index)

    def g_columns(self, index=None):
        return self.ws_obj(self.active_sheet).g_columns(index)

    def g_names(self, index=None):
        coll = NamesColl(self)
        return coll if index is None else coll.g_item(index)

    def g_worksheetfunction(self):
        return WorksheetFunctionObj(self)

    def g_caller(self, index=None):
        if self.caller is None:
            return VErr(2023)
        s, r, c = self.caller
        return RangeObj(self, s, [Rect(r, c, r, c)])

    def g_volatile(self, volatile=True):
        return EMPTY

    def g_calculate(self):
        self.flush()

    def g_calculatefull(self):
        self.flush()
        self.book.recalc_all()

    g_calculatefullrebuild = g_calculatefull

    def g_evaluate(self, name):
        return self.evaluate(name)

    def g_run(self, macro, *args):
        name = to_str(macro)
        if "!" in name:
            name = name.split("!")[-1]
        name = name.strip("'")
        p, inst = self.it.find_proc(name)
        if p is None:
            raise VBARuntimeError(1004, f"Cannot run the macro '{name}'")
        return self.it.call_proc(p, inst, [(False, a) for a in args], {})

    def g_wait(self, time):
        """Application.Wait Now + TimeValue("0:00:02"): sleep (at most a minute), stoppable."""
        import datetime as _dt
        import time as _time

        from .values import to_date

        target = serial_to_datetime(to_date(time))
        end = _time.monotonic() + min(60.0, max(0.0, (target - _dt.datetime.now()).total_seconds()))
        while _time.monotonic() < end:
            self.it.tick_check()
            _time.sleep(min(0.05, max(0.0, end - _time.monotonic())))
        return True

    def g_ontime(self, *args):
        raise VBAUnsupported("Application.OnTime")

    def g_union(self, *ranges):
        rs = [r for r in ranges if r is not MISSING]
        if not rs or not all(isinstance(r, RangeObj) for r in rs):
            raise VBARuntimeError(13)
        sheet = rs[0].sheet
        rects = []
        for r in rs:
            if r.sheet is not sheet:
                raise VBARuntimeError(1004, "Method 'Union' of object '_Application' failed")
            rects.extend(r.rects)
        return RangeObj(self, sheet, rects)

    def g_intersect(self, *ranges):
        rs = [r for r in ranges if r is not MISSING]
        if not rs or not all(isinstance(r, RangeObj) for r in rs):
            raise VBARuntimeError(13)
        sheet = rs[0].sheet
        cur = list(rs[0].rects)
        for r in rs[1:]:
            if r.sheet is not sheet:
                return NOTHING
            nxt = []
            for a in cur:
                for b in r.rects:
                    r1, c1, r2, c2 = max(a.r1, b.r1), max(a.c1, b.c1), min(a.r2, b.r2), min(a.c2, b.c2)
                    if r1 <= r2 and c1 <= c2:
                        nxt.append(Rect(r1, c1, r2, c2))
            cur = nxt
            if not cur:
                return NOTHING
        return RangeObj(self, sheet, cur)

    def g_inputbox(self, prompt, title=None, default=None, left=None, top=None, helpfile=None,
                   helpcontextid=None, type=None):
        host = self.host
        t = "Input" if title is None else to_str(title)
        d = "" if default is None else to_str(self.it.scalar(default)) if not isinstance(default, RangeObj) else \
            default.g_address(False, False)
        typ = 2 if type is None else to_int(type)
        while True:
            r = host.inputbox(to_str(prompt), t, d) if host is not None else None
            if r is None:
                return False
            if typ & 8:
                try:
                    return self.parse_ref(r, self.active_sheet)
                except VBARuntimeError:
                    if host is not None:
                        host.msgbox("The reference isn't valid.", 0, "Microsoft Excel")
                    continue
            if typ & 1:
                n = is_numeric(r) and r.strip() != ""
                if n:
                    from .values import to_num

                    return to_num(r)
                if host is not None:
                    host.msgbox("Number is not valid.", 0, "Microsoft Excel")
                continue
            if typ & 4:
                low = r.strip().lower()
                if low in ("true", "false"):
                    return low == "true"
            return r

    def g_goto(self, reference=None, scroll=None):
        if isinstance(reference, RangeObj):
            reference.g_select()

    def g_version(self):
        return "16.0"

    def g_name(self):
        return "Microsoft Excel"

    def g_username(self):
        return "tse"

    def g_operatingsystem(self):
        return "tse"

    def g_pathseparator(self):
        return "/"

    def g_decimalseparator(self):
        return "."

    def g_thousandsseparator(self):
        return ","

    def g_international(self, index=None):
        return Sink("International") if index is None else 0

    def g_activewindow(self):
        return Sink("Window")

    g_windows = g_activewindow

    def g_commandbars(self, *a):
        return Sink("CommandBars")

    def g_cutcopymode(self):
        return self.props["cutcopymode"]

    def s_cutcopymode(self, value):
        self.props["cutcopymode"] = value
        if value is False or (is_numeric(value) and to_int(value) == 0):
            self.clipboard = None

    def g_statusbar(self):
        return self.props["statusbar"]

    def s_statusbar(self, value):
        self.props["statusbar"] = value
        if self.host is not None:
            self.host.status("" if value is False else to_str(value))

    def vba_get(self, name, args, kwargs):
        low = name.lower()
        if low in self.props and getattr(self, "g_" + low, None) is None:
            return self.props[low]
        if getattr(self, "g_" + low, None) is None:
            # Application.Max(...), Application.VLookup(...): worksheet functions returning errors
            up = name.upper()
            if up in FUNCTIONS or up.replace("_", ".") in FUNCTIONS:
                return self.worksheet_function(name, list(args), kwargs, raise_errors=False)
        return super().vba_get(name, args, kwargs)

    def vba_let(self, name, args, kwargs, value, is_set=False):
        low = name.lower()
        if low in self.props and getattr(self, "s_" + low, None) is None:
            self.props[low] = value
            if low == "calculation" and to_int(value) == -4105:
                self.flush()
            return
        super().vba_let(name, args, kwargs, value, is_set)


class ExcelGlobals(VObject):
    """Names Excel makes global in VBA (Range, Cells, ActiveSheet...)."""

    vba_typename = "Global"
    _NAMES = {"application", "activesheet", "activeworkbook", "activecell", "selection", "range", "cells", "rows",
              "columns", "worksheets", "sheets", "workbooks", "thisworkbook", "names", "worksheetfunction",
              "calculate", "evaluate", "intersect", "union", "run", "activewindow", "windows", "commandbars"}

    def __init__(self, app_getter):
        self._app = app_getter

    def vba_get(self, name, args, kwargs):
        return self._app().vba_get(name, args, kwargs)

    def vba_let(self, name, args, kwargs, value, is_set=False):
        self._app().vba_let(name, args, kwargs, value, is_set)

    def __getattr__(self, attr):
        if attr.startswith("g_") and attr[2:] in ExcelGlobals._NAMES:
            return getattr(self._app(), attr)
        raise AttributeError(attr)


def _split_union(s: str) -> list[str]:
    parts, depth, cur, q = [], 0, [], False
    for ch in s:
        if ch == "'":
            q = not q
        if not q:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            elif ch == "," and depth == 0:
                parts.append("".join(cur))
                cur = []
                continue
        cur.append(ch)
    parts.append("".join(cur))
    return [p for p in parts if p.strip()]


# ---------------------------------------------------------------------- workbook & sheets


class WorkbookObj(XLObject):
    vba_typename = "Workbook"

    def __init__(self, app: Application):
        self.app = app

    def g_name(self):
        import os

        return os.path.basename(self.app.book.path) if self.app.book.path else "Book1"

    def g_fullname(self):
        return self.app.book.path or self.g_name()

    def g_path(self):
        import os

        return os.path.dirname(self.app.book.path) if self.app.book.path else ""

    def g_worksheets(self, index=None):
        return self.app.g_worksheets(index)

    g_sheets = g_worksheets

    def g_activesheet(self):
        return self.app.g_activesheet()

    def g_application(self):
        return self.app

    g_parent = g_application

    def g_names(self, index=None):
        return self.app.g_names(index)

    def g_codename(self):
        return "ThisWorkbook"

    def g_saved(self):
        return not self.app.book.modified

    def s_saved(self, value):
        self.app.book.modified = not to_bool(value)

    def g_save(self):
        self.app.commit()
        if self.app.host is None:
            raise VBAUnsupported("Workbook.Save")
        self.app.host.save()

    def g_close(self, savechanges=None, filename=None, routeworkbook=None):
        raise VBAUnsupported("Workbook.Close")

    def g_saveas(self, *args):
        raise VBAUnsupported("Workbook.SaveAs")

    def g_activate(self):
        return EMPTY

    def g_windows(self, *a):
        return Sink("Windows")

    def g_readonly(self):
        return False

    def vba_iter(self):
        raise VBARuntimeError(438)


class WorkbooksColl(XLObject):
    vba_typename = "Workbooks"
    default_member = "item"

    def __init__(self, app):
        self.app = app

    def g_count(self):
        return 1

    def g_item(self, index):
        if isinstance(index, str):
            if index.lower() not in (self.app.wb_obj().g_name().lower(), ):
                raise VBARuntimeError(9)
        elif to_int(index) != 1:
            raise VBARuntimeError(9)
        return self.app.wb_obj()

    def g_open(self, *a, **k):
        raise VBAUnsupported("Workbooks.Open")

    def g_add(self, *a):
        raise VBAUnsupported("Workbooks.Add")

    def vba_iter(self):
        return iter([self.app.wb_obj()])


class SheetsColl(XLObject):
    vba_typename = "Sheets"
    default_member = "item"

    def __init__(self, app):
        self.app = app

    def g_count(self):
        return len(self.app.book.sheets)

    def g_item(self, index):
        book = self.app.book
        if isinstance(index, (WorksheetObj,)):
            return index
        if isinstance(index, str):
            s = book.sheet_by_name(index)
            if s is None:
                raise VBARuntimeError(9)
            return self.app.ws_obj(s)
        i = to_int(index)
        if not 1 <= i <= len(book.sheets):
            raise VBARuntimeError(9)
        return self.app.ws_obj(book.sheets[i - 1])

    def g_add(self, before=None, after=None, count=1, type=None):
        from ..model import structure

        app = self.app
        app.begin()
        app.commit()
        book = app.book
        idx = None
        if isinstance(before, WorksheetObj):
            idx = book.sheets.index(before.sheet)
        elif isinstance(after, WorksheetObj):
            idx = book.sheets.index(after.sheet) + 1
        else:
            idx = book.sheets.index(app.active_sheet)
        sheet = None
        for _ in range(max(1, to_int(count))):
            sheet = structure.add_sheet(book, None, idx)
        app.structure_changed()
        app.active_sheet = sheet
        app.selections[sheet] = ([Rect(1, 1, 1, 1)], (1, 1))
        return app.ws_obj(sheet)

    def g_select(self, replace=None):
        return EMPTY

    def vba_iter(self):
        return iter([self.app.ws_obj(s) for s in self.app.book.sheets])


class WorksheetObj(XLObject):
    vba_typename = "Worksheet"
    default_member = "_default"

    def __init__(self, app: Application, sheet):
        self.app = app
        self.sheet = sheet

    def vba_default_get(self, args, kwargs):
        raise VBARuntimeError(438, "Worksheet has no default property")

    def _rng(self, rects) -> "RangeObj":
        return RangeObj(self.app, self.sheet, rects)

    def g_name(self):
        return self.sheet.name

    def s_name(self, value):
        from ..model import structure

        app = self.app
        app.begin()
        app.commit()
        try:
            structure.rename_sheet(app.book, self.sheet, to_str(value))
        except ValueError as e:
            raise VBARuntimeError(1004, str(e)) from None
        app.structure_changed()

    def g_codename(self):
        return getattr(self.sheet.ws.sheet_properties, "codeName", None) or self.sheet.name

    def g_index(self):
        return self.app.book.sheets.index(self.sheet) + 1

    def g_range(self, cell1, cell2=None):
        return self.app.range_of(self.sheet, cell1, cell2)

    def g_cells(self, rowindex=None, columnindex=None):
        all_cells = self._rng([Rect(1, 1, MAX_ROW, MAX_COL)])
        if rowindex is None:
            return all_cells
        return all_cells.g_item(rowindex, columnindex)

    def g_rows(self, index=None):
        r = RangeObj(self.app, self.sheet, [Rect(1, 1, MAX_ROW, MAX_COL)], "rows")
        return r if index is None else r.g_item(index)

    def g_columns(self, index=None):
        r = RangeObj(self.app, self.sheet, [Rect(1, 1, MAX_ROW, MAX_COL)], "cols")
        return r if index is None else r.g_item(index)

    def g_usedrange(self):
        cells = self.sheet.ws._cells
        if not cells:
            return self._rng([Rect(1, 1, 1, 1)])
        rows = [r for (r, c) in cells]
        cols = [c for (r, c) in cells]
        mr, mc = self.sheet.spill.extent() if self.sheet.spill.anchors else (0, 0)
        return self._rng([Rect(min(rows), min(cols), max(max(rows), mr), max(max(cols), mc))])

    def g_activate(self):
        self.app.active_sheet = self.sheet
        self.app.selections.setdefault(self.sheet, ([Rect(1, 1, 1, 1)], (1, 1)))

    def g_select(self, replace=None):
        self.g_activate()

    def g_delete(self):
        from ..model import structure

        app = self.app
        book = app.book
        if len(book.sheets) <= 1:
            raise VBARuntimeError(1004, "A workbook must contain at least one visible worksheet")
        if app.props.get("displayalerts", True) and app.host is not None:
            if app.host.msgbox(f"Delete the sheet '{self.sheet.name}'? This can't be undone.", 1,
                               "Microsoft Excel") != 1:
                return False
        app.begin()
        app.commit()
        idx = book.sheets.index(self.sheet)
        structure.remove_sheet(book, self.sheet)
        app.selections.pop(self.sheet, None)
        if app.active_sheet is self.sheet:
            app.active_sheet = book.sheets[max(0, idx - 1)]
        app.structure_changed()
        app.wrote = False  # the undo history was cleared
        return True

    def g_visible(self):
        st = self.sheet.ws.sheet_state
        return -1 if st == "visible" else (2 if st == "veryHidden" else 0)

    def s_visible(self, value):
        if isinstance(value, bool):
            v = -1 if value else 0
        else:
            v = to_int(value)
        self.app.begin()
        self.sheet.ws.sheet_state = "visible" if v == -1 or v == 1 else ("veryHidden" if v == 2 else "hidden")
        self.app.book.modified = True
        self.app.layout_changed = True
        self.app.wrote = True

    def g_calculate(self):
        self.app.flush()

    def g_parent(self):
        return self.app.wb_obj()

    def g_application(self):
        return self.app

    def g_next(self):
        sheets = self.app.book.sheets
        i = sheets.index(self.sheet)
        return self.app.ws_obj(sheets[i + 1]) if i + 1 < len(sheets) else NOTHING

    def g_previous(self):
        sheets = self.app.book.sheets
        i = sheets.index(self.sheet)
        return self.app.ws_obj(sheets[i - 1]) if i > 0 else NOTHING

    def g_evaluate(self, name):
        saved = self.app.active_sheet
        self.app.active_sheet = self.sheet
        try:
            return self.app.evaluate(name)
        finally:
            self.app.active_sheet = saved

    def g_protect(self, *a, **k):
        return EMPTY

    g_unprotect = g_protect

    def g_protectcontents(self):
        return False

    def g_paste(self, destination=None, link=None):
        app = self.app
        if app.clipboard is None:
            raise VBARuntimeError(1004, "Paste method of Worksheet class failed")
        if isinstance(destination, RangeObj):
            dest = destination
        else:
            r, c = app.selections.get(self.sheet, ([Rect(1, 1, 1, 1)], (1, 1)))[1]
            dest = RangeObj(app, self.sheet, [Rect(r, c, r, c)])
        dest._paste(app.clipboard[0], cut=app.clipboard[1])

    def g_sort(self):
        s = self.__dict__.get("_sort")
        if s is None:
            s = self.__dict__["_sort"] = SortObj(self)
        return s

    def g_autofiltermode(self):
        return bool(getattr(self.sheet.ws, "auto_filter", None) and self.sheet.ws.auto_filter.ref)

    def s_autofiltermode(self, value):
        return None

    def g_showalldata(self):
        return EMPTY

    def g_type(self):
        return -4167

    def g_standardwidth(self):
        return 8.43

    def g_names(self, index=None):
        return self.app.g_names(index)

    def g_shapes(self, *a):
        return Sink("Shapes")

    def g_pagesetup(self):
        return Sink("PageSetup")

    def g_tab(self):
        return Sink("Tab")

    def g_hyperlinks(self, *a):
        return Sink("Hyperlinks")

    def g_listobjects(self, *a):
        raise VBAUnsupported("Worksheet.ListObjects")

    def g_enablecalculation(self):
        return True

    def s_enablecalculation(self, value):
        return None

    def g_scrollarea(self):
        return ""

    def s_scrollarea(self, value):
        return None

    def g_displaypagebreaks(self):
        return False

    def s_displaypagebreaks(self, value):
        return None

    def g_copy(self, *a, **k):
        raise VBAUnsupported("Worksheet.Copy")

    def g_move(self, *a, **k):
        raise VBAUnsupported("Worksheet.Move")


class NamesColl(XLObject):
    vba_typename = "Names"
    default_member = "item"

    def __init__(self, app):
        self.app = app

    def _list(self):
        from ..model import names

        return names.list_names(self.app.book)

    def g_count(self):
        return len(self._list())

    def g_item(self, index=None, indexlocal=None, refersto=None):
        items = self._list()
        if isinstance(index, str):
            low = index.lower()
            for n in items:
                if n.name.lower() == low:
                    return NameObj(self.app, n)
            raise VBARuntimeError(1004, f"No name '{index}'")
        i = to_int(index)
        if not 1 <= i <= len(items):
            raise VBARuntimeError(9)
        return NameObj(self.app, items[i - 1])

    def g_add(self, name=None, refersto=None, visible=None, macrotype=None, shortcutkey=None, category=None,
              namelocal=None, referstolocal=None, categorylocal=None, referstor1c1=None, referstor1c1local=None):
        from ..model import names

        app = self.app
        app.begin()
        app.commit()
        if isinstance(refersto, RangeObj):
            ref = "=" + refersto.g_address(True, True, 1, True, local=False)
        else:
            ref = to_str(refersto if refersto is not None else referstolocal)
        if not ref.startswith("="):
            ref = "=" + ref
        try:
            info = names.set_name(app.book, to_str(name), ref, None, app.active_sheet)
        except ValueError as e:
            raise VBARuntimeError(1004, str(e)) from None
        app.wrote = True
        app._index.clear()
        return NameObj(app, info)

    def vba_iter(self):
        return iter([NameObj(self.app, n) for n in self._list()])


class NameObj(XLObject):
    vba_typename = "Name"
    default_member = "refersto"

    def __init__(self, app, info):
        self.app, self.info = app, info

    def g_name(self):
        return self.info.name

    def g_refersto(self):
        return self.info.refers_to

    g_value = g_refersto

    def g_referstorange(self):
        from ..model import names

        res = names.resolve_rect(self.app.book, self.info.name, self.info.scope or self.app.active_sheet)
        if res is None:
            raise VBARuntimeError(1004, "Application-defined or object-defined error")
        return RangeObj(self.app, res[0], [res[1]])

    def g_delete(self):
        from ..model import names

        self.app.begin()
        self.app.commit()
        names.delete_name(self.app.book, self.info.name, self.info.scope)
        self.app.wrote = True

    def g_visible(self):
        return True


class WorksheetFunctionObj(XLObject):
    vba_typename = "WorksheetFunction"

    def __init__(self, app):
        self.app = app

    def vba_get(self, name, args, kwargs):
        return self.app.worksheet_function(name, list(args), kwargs, raise_errors=True)


# ---------------------------------------------------------------------- ranges


class RangeObj(XLObject):
    vba_typename = "Range"

    def __init__(self, app: Application, sheet, rects: list, mode: str = "cells"):
        self.app = app
        self.sheet = sheet
        self.rects = rects
        self.mode = mode  # "cells", or "rows"/"cols" for Rows/Columns collections

    def __repr__(self):
        return f"Range({self.sheet.name}!{','.join(r.a1() for r in self.rects)})"

    @property
    def r(self) -> Rect:
        return self.rects[0]

    def bounds(self) -> Rect:
        rs = self.rects
        return Rect(min(r.r1 for r in rs), min(r.c1 for r in rs), max(r.r2 for r in rs), max(r.c2 for r in rs))

    def _new(self, rect: Rect, mode: str = "cells") -> "RangeObj":
        if rect.r1 < 1 or rect.c1 < 1 or rect.r2 > MAX_ROW or rect.c2 > MAX_COL:
            raise VBARuntimeError(1004, "Application-defined or object-defined error")
        return RangeObj(self.app, self.sheet, [rect], mode)

    def _clip(self, rect: Rect) -> Rect:
        """Limit a whole-column/row rectangle to the used part of the sheet."""
        s = self.sheet
        mr = max(s.max_row, 1)
        mc = max(s.max_col, 1)
        return Rect(rect.r1, rect.c1, min(rect.r2, max(mr, rect.r1)), min(rect.c2, max(mc, rect.c1)))

    def cells(self):
        for rect in self.rects:
            for r in range(rect.r1, rect.r2 + 1):
                for c in range(rect.c1, rect.c2 + 1):
                    yield r, c

    # ------------------------------------------------------------ default member and iteration
    def vba_default_get(self, args, kwargs):
        if args or kwargs:
            return self.g_item(*args, **kwargs)
        return self.g_value()

    def vba_default_let(self, args, kwargs, value):
        if args or kwargs:
            self.g_item(*args, **kwargs).s_value(value)
            return
        self.s_value(value)

    def vba_iter(self):
        if self.mode == "rows":
            out = []
            for rect in self.rects:
                rr = self._clip(rect) if rect.r2 - rect.r1 > 100000 else rect
                out += [self._new(Rect(r, rect.c1, r, rect.c2)) for r in range(rr.r1, rr.r2 + 1)]
            return iter(out)
        if self.mode == "cols":
            out = []
            for rect in self.rects:
                rr = self._clip(rect) if rect.c2 - rect.c1 > 1000 else rect
                out += [self._new(Rect(rect.r1, c, rect.r2, c)) for c in range(rr.c1, rr.c2 + 1)]
            return iter(out)

        def gen():
            for rect in self.rects:
                rr = rect
                if rect.rows * rect.cols > 1_000_000:
                    rr = self._clip(rect)
                for r in range(rr.r1, rr.r2 + 1):
                    for c in range(rr.c1, rr.c2 + 1):
                        yield RangeObj(self.app, self.sheet, [Rect(r, c, r, c)])

        return gen()

    # ------------------------------------------------------------ values
    def g_value(self, rangevaluedatatype=None):
        return self._values(False)

    def g_value2(self):
        return self._values(True)

    def _values(self, value2: bool):
        a = self.r
        app = self.app
        if a.rows == 1 and a.cols == 1:
            return app.cell_value(self.sheet, a.r1, a.c1, value2)
        if a.rows * a.cols > 5_000_000:
            raise VBARuntimeError(7)
        app.flush()
        book = app.book
        sheet = self.sheet
        rows = []
        for r in range(a.r1, a.r2 + 1):
            rows.append([app.to_vba(book.get_value(sheet, r, c), sheet, r, c, value2) for c in range(a.c1, a.c2 + 1)])
        return VBAArray.from_rows(rows, 1)

    def s_value(self, value, rangevaluedatatype=None):
        self._assign(value, None)

    s_value2 = s_value

    def _assign(self, value, kind: str | None):
        """kind: None (values), 'formula' (A1 text adjusted per cell), 'r1c1'."""
        app = self.app
        if isinstance(value, VObject) and not isinstance(value, RangeObj):
            value = app.it.scalar(value)
        if isinstance(value, RangeObj):
            value = value._values(False) if value.r.rows * value.r.cols > 1 else value.g_value()
        app.begin()
        sheet = self.sheet
        for a in self.rects:
            if a.rows * a.cols > 2_000_000:
                raise VBARuntimeError(7)
            if isinstance(value, VBAArray):
                if value.ndim == 1:
                    lo = value.lbound(1)
                    get = (lambda i, j, lo=lo, n=len(value.data): value.data[j] if j < n else VErr(2042))
                elif value.ndim == 2:
                    (r1, r2), (c1, c2) = value.bounds
                    nr, nc = r2 - r1 + 1, c2 - c1 + 1

                    def get(i, j, nr=nr, nc=nc):
                        if i < nr and j < nc:
                            return value.data[i + j * nr]
                        return VErr(2042)
                else:
                    raise VBARuntimeError(13)
                for i in range(a.rows):
                    for j in range(a.cols):
                        v = get(i, j)
                        self._write(a.r1 + i, a.c1 + j, v, kind, 0, 0)
                continue
            if kind is not None and isinstance(value, str) and value.startswith("="):
                for i in range(a.rows):
                    for j in range(a.cols):
                        self._write(a.r1 + i, a.c1 + j, value, kind, i, j)
                continue
            for r in range(a.r1, a.r2 + 1):
                for c in range(a.c1, a.c2 + 1):
                    self._write(r, c, value, None, 0, 0)

    def _write(self, r, c, v, kind, dr, dc):
        app = self.app
        if kind is not None and isinstance(v, str) and v.startswith("="):
            if kind == "r1c1":
                v = r1c1_to_a1(v, r, c)
            elif dr or dc:
                v = translate(v, dr, dc)
            app.write_value(self.sheet, r, c, v)
            return
        app.write_value(self.sheet, r, c, v)

    def g_formula(self):
        a = self.r
        if a.rows == 1 and a.cols == 1:
            return self.sheet.input_text(a.r1, a.c1)
        return VBAArray.from_rows([[self.sheet.input_text(r, c) for c in range(a.c1, a.c2 + 1)]
                                   for r in range(a.r1, a.r2 + 1)], 1)

    def s_formula(self, value):
        self._assign(value, "formula")

    g_formula2 = g_formula
    s_formula2 = s_formula
    g_formulalocal = g_formula
    s_formulalocal = s_formula

    def g_formular1c1(self):
        a = self.r

        def one(r, c):
            t = self.sheet.input_text(r, c)
            return a1_to_r1c1(t, r, c) if t.startswith("=") else t

        if a.rows == 1 and a.cols == 1:
            return one(a.r1, a.c1)
        return VBAArray.from_rows([[one(r, c) for c in range(a.c1, a.c2 + 1)] for r in range(a.r1, a.r2 + 1)], 1)

    def s_formular1c1(self, value):
        self._assign(value, "r1c1")

    s_formular1c1local = s_formular1c1
    g_formular1c1local = g_formular1c1

    def g_formulaarray(self):
        return self.g_formula()

    def s_formulaarray(self, value):
        raise VBAUnsupported("Range.FormulaArray")

    def g_hasformula(self):
        vals = [self.sheet.is_formula(r, c) for r, c in self._some_cells()]
        if all(vals):
            return True
        if not any(vals):
            return False
        return NULL

    def _some_cells(self):
        a = self._clip(self.r)
        return [(r, c) for r in range(a.r1, a.r2 + 1) for c in range(a.c1, a.c2 + 1)]

    def g_text(self):
        from ..format.numfmt import format_value

        a = self.r
        self.app.flush()
        v = self.app.book.get_value(self.sheet, a.r1, a.c1)
        return format_value(v, self.sheet.number_format(a.r1, a.c1), self.app.book.epoch1904)[0]

    def g_numberformat(self):
        a = self.r
        fmts = {self.sheet.number_format(r, c) for r, c in self._some_cells()[:10000]}
        return fmts.pop() if len(fmts) == 1 else NULL

    def s_numberformat(self, value):
        self.app.begin()
        fmt = to_str(value)
        for a in self.rects:
            a = self._clip(a) if a.rows * a.cols > 100000 else a
            for r, c in a.cells():
                self.app.book.set_style(self.sheet, r, c, number_format=fmt)
                self.app.wrote = True

    g_numberformatlocal = g_numberformat
    s_numberformatlocal = s_numberformat

    # ------------------------------------------------------------ geometry
    def g_row(self):
        return self.r.r1

    def g_column(self):
        return self.r.c1

    def g_count(self):
        if self.mode == "rows":
            return sum(a.rows for a in self.rects)
        if self.mode == "cols":
            return sum(a.cols for a in self.rects)
        return sum(a.rows * a.cols for a in self.rects)

    g_countlarge = g_count

    def g_rows(self, index=None):
        r = RangeObj(self.app, self.sheet, self.rects[:1], "rows")
        return r if index is None else r.g_item(index)

    def g_columns(self, index=None):
        r = RangeObj(self.app, self.sheet, self.rects[:1], "cols")
        return r if index is None else r.g_item(index)

    def g_cells(self, rowindex=None, columnindex=None):
        r = RangeObj(self.app, self.sheet, self.rects, "cells")
        return r if rowindex is None else r.g_item(rowindex, columnindex)

    def g_item(self, rowindex, columnindex=None):
        a = self.r
        if self.mode == "rows" and columnindex is None:
            if isinstance(rowindex, str):
                return self._rows_spec(rowindex)
            i = to_int(rowindex)
            return self._new(Rect(a.r1 + i - 1, a.c1, a.r1 + i - 1, a.c2))
        if self.mode == "cols" and columnindex is None:
            if isinstance(rowindex, str):
                return self._cols_spec(rowindex)
            j = to_int(rowindex)
            return self._new(Rect(a.r1, a.c1 + j - 1, a.r2, a.c1 + j - 1))
        if columnindex is None:
            if isinstance(rowindex, str):
                return self.app.range_of(self.sheet, rowindex)._offset_from(a.r1, a.c1)
            i = to_int(rowindex)
            w = a.cols
            r = a.r1 + (i - 1) // w
            c = a.c1 + (i - 1) % w
            return self._new(Rect(r, c, r, c))
        i = to_int(rowindex)
        if isinstance(columnindex, str):
            j = col_index(columnindex.strip().upper())
            if not 1 <= j <= MAX_COL or not columnindex.strip().isalpha():
                raise VBARuntimeError(13)
        else:
            j = to_int(columnindex)
        r, c = a.r1 + i - 1, a.c1 + j - 1
        return self._new(Rect(r, c, r, c))

    def _offset_from(self, r0, c0):
        """A range given relative to another one's top-left (Range("B2").Range("A1") is B2)."""
        if r0 == 1 and c0 == 1:
            return self
        return RangeObj(self.app, self.sheet, [Rect(x.r1 + r0 - 1, x.c1 + c0 - 1, x.r2 + r0 - 1, x.c2 + c0 - 1)
                                               for x in self.rects], self.mode)

    def _rows_spec(self, spec: str):
        m = re.fullmatch(r"\s*\$?(\d+)\s*(?::\s*\$?(\d+))?\s*", spec)
        if not m:
            raise VBARuntimeError(13)
        r1 = int(m.group(1))
        r2 = int(m.group(2) or r1)
        a = self.r
        return self._new(Rect(a.r1 + min(r1, r2) - 1, a.c1, a.r1 + max(r1, r2) - 1, a.c2))

    def _cols_spec(self, spec: str):
        m = re.fullmatch(r"\s*\$?([A-Za-z]{1,3})\s*(?::\s*\$?([A-Za-z]{1,3}))?\s*", spec)
        if not m:
            raise VBARuntimeError(13)
        c1 = col_index(m.group(1).upper())
        c2 = col_index((m.group(2) or m.group(1)).upper())
        a = self.r
        return self._new(Rect(a.r1, a.c1 + min(c1, c2) - 1, a.r2, a.c1 + max(c1, c2) - 1))

    def g_range(self, cell1, cell2=None):
        rel = self.app.range_of(self.sheet, cell1, cell2)
        return rel._offset_from(self.r.r1, self.r.c1)

    def g_offset(self, rowoffset=0, columnoffset=0):
        dr, dc = to_int(rowoffset), to_int(columnoffset)
        return RangeObj(self.app, self.sheet, [self._shift(a, dr, dc) for a in self.rects], self.mode)

    def _shift(self, a: Rect, dr, dc) -> Rect:
        n = Rect(a.r1 + dr, a.c1 + dc, a.r2 + dr, a.c2 + dc)
        if n.r1 < 1 or n.c1 < 1 or n.r2 > MAX_ROW or n.c2 > MAX_COL:
            raise VBARuntimeError(1004, "Application-defined or object-defined error")
        return n

    def g_resize(self, rowsize=None, columnsize=None):
        a = self.r
        nr = a.rows if rowsize is None else to_int(rowsize)
        nc = a.cols if columnsize is None else to_int(columnsize)
        if nr < 1 or nc < 1:
            raise VBARuntimeError(1004, "Application-defined or object-defined error")
        return self._new(Rect(a.r1, a.c1, a.r1 + nr - 1, a.c1 + nc - 1))

    def g_entirerow(self):
        return RangeObj(self.app, self.sheet, [Rect(a.r1, 1, a.r2, MAX_COL) for a in self.rects], "rows")

    def g_entirecolumn(self):
        return RangeObj(self.app, self.sheet, [Rect(1, a.c1, MAX_ROW, a.c2) for a in self.rects], "cols")

    def g_end(self, direction):
        d = to_int(direction)
        a = self.r
        r, c = a.r1, a.c1
        by_col, by_row = self.app.index(self.sheet)
        if d in (-4162, -4121):  # up, down
            r = _end(by_col.get(c, []), r, -1 if d == -4162 else 1, MAX_ROW)
        elif d in (-4159, -4161):  # left, right
            c = _end(by_row.get(r, []), c, -1 if d == -4159 else 1, MAX_COL)
        else:
            raise VBARuntimeError(5)
        return self._new(Rect(r, c, r, c))

    def g_currentregion(self):
        a = self.r
        app = self.app
        app.flush()
        book, sheet = app.book, self.sheet

        def filled(rr, cc):
            if rr < 1 or cc < 1:
                return False
            v = book.get_value(sheet, rr, cc)
            return v is not None and v != ""

        r1, c1, r2, c2 = a.r1, a.c1, a.r2, a.c2
        changed = True
        while changed:
            changed = False
            if r1 > 1 and any(filled(r1 - 1, cc) for cc in range(max(1, c1 - 1), c2 + 2)):
                r1 -= 1
                changed = True
            if r2 < MAX_ROW and r2 <= sheet.max_row and any(filled(r2 + 1, cc) for cc in range(max(1, c1 - 1), c2 + 2)):
                r2 += 1
                changed = True
            if c1 > 1 and any(filled(rr, c1 - 1) for rr in range(max(1, r1 - 1), r2 + 2)):
                c1 -= 1
                changed = True
            if c2 < MAX_COL and c2 <= sheet.max_col and any(filled(rr, c2 + 1) for rr in range(max(1, r1 - 1), r2 + 2)):
                c2 += 1
                changed = True
        return self._new(Rect(r1, c1, r2, c2))

    def g_address(self, rowabsolute=True, columnabsolute=True, referencestyle=1, external=False,
                  relativeto=None, local=True):
        ra, ca = to_bool(rowabsolute), to_bool(columnabsolute)
        r1c1 = to_int(referencestyle) == -4150
        parts = []
        for a in self.rects:
            parts.append(_address(a, ra, ca, r1c1, relativeto))
        s = ",".join(parts)
        if to_bool(external):
            s = f"{quote_sheet(self.sheet.name)}!{s}" if not local else \
                f"[{self.app.wb_obj().g_name()}]{self.sheet.name}!{s}"
        return s

    def g_worksheet(self):
        return self.app.ws_obj(self.sheet)

    g_parent = g_worksheet

    def g_application(self):
        return self.app

    def g_areas(self, index=None):
        coll = AreasColl(self)
        return coll if index is None else coll.g_item(index)

    def g_mergecells(self):
        return any(self.sheet.merged_at(r, c) is not None for r, c in self._some_cells()[:1000])

    def s_mergecells(self, value):
        raise VBAUnsupported("Merging cells")

    def g_mergearea(self):
        m = self.sheet.merged_at(self.r.r1, self.r.c1)
        if m is None:
            return self
        return self._new(Rect(m.min_row, m.min_col, m.max_row, m.max_col))

    def g_merge(self, across=None):
        raise VBAUnsupported("Range.Merge")

    g_unmerge = g_merge

    # ------------------------------------------------------------ selection
    def g_select(self):
        app = self.app
        app.active_sheet = self.sheet
        a = self.r
        app.selections[self.sheet] = (list(self.rects), (a.r1, a.c1))
        return True

    def g_activate(self):
        app = self.app
        app.active_sheet = self.sheet
        rects, _ = app.selections.get(self.sheet, ([], None))
        a = self.r
        if not any(x.contains(a.r1, a.c1) for x in rects):
            rects = [Rect(a.r1, a.c1, a.r1, a.c1)]
        app.selections[self.sheet] = (rects, (a.r1, a.c1))
        return True

    def g_show(self):
        return True

    # ------------------------------------------------------------ editing
    def g_clear(self):
        self._clear(True)

    def g_clearcontents(self):
        self._clear(False)

    def _clear(self, formats: bool):
        app = self.app
        app.begin()
        for a in self.rects:
            a = app.book.clip(self.sheet, a)
            app.book.clear(self.sheet, a, formats=formats)
            for r, c in list(app.book.clip(self.sheet, a).cells()) if a.rows * a.cols <= 200000 else ():
                app.touched(self.sheet, r, c, False)
            app.wrote = True
        app._index.pop(self.sheet, None)

    def g_clearformats(self):
        from openpyxl.styles.cell_style import StyleArray

        app = self.app
        app.begin()
        for a in self.rects:
            a = app.book.clip(self.sheet, a)
            for r, c in a.cells():
                if (r, c) in self.sheet.ws._cells:
                    app.book.set_style(self.sheet, r, c, _style=StyleArray())
            app.wrote = True

    def g_clearcomments(self):
        return EMPTY

    def g_clearnotes(self):
        return EMPTY

    def _rows_or_cols(self):
        """For Insert/Delete: ('row', idx, n) or ('col', idx, n) if this is entire rows/columns."""
        a = self.r
        if a.c1 == 1 and a.c2 == MAX_COL:
            return "row", a.r1, a.rows
        if a.r1 == 1 and a.r2 == MAX_ROW:
            return "col", a.c1, a.cols
        return None

    def g_delete(self, shift=None):
        from ..model import structure

        rc = self._rows_or_cols()
        if rc is None:
            if self.mode in ("rows", "cols"):
                a = self.r
                rc = ("row", a.r1, a.rows) if self.mode == "rows" else ("col", a.c1, a.cols)
            else:
                raise VBAUnsupported("Deleting cells and shifting the others (delete entire rows or columns)")
        app = self.app
        app.begin()
        app.commit()
        axis, idx, n = rc
        try:
            structure.delete(app.book, self.sheet, axis, idx, n)
        except ValueError as e:
            raise VBARuntimeError(1004, str(e)) from None
        app.structure_changed()
        return True

    def g_insert(self, shift=None, copyorigin=None):
        from ..model import structure

        rc = self._rows_or_cols()
        if rc is None:
            if self.mode in ("rows", "cols"):
                a = self.r
                rc = ("row", a.r1, a.rows) if self.mode == "rows" else ("col", a.c1, a.cols)
            else:
                raise VBAUnsupported("Inserting cells and shifting the others (insert entire rows or columns)")
        app = self.app
        app.begin()
        app.commit()
        axis, idx, n = rc
        try:
            structure.insert(app.book, self.sheet, axis, idx, n)
        except ValueError as e:
            raise VBARuntimeError(1004, str(e)) from None
        app.structure_changed()
        return True

    def g_copy(self, destination=None):
        app = self.app
        clip = app.book.capture(self.sheet, self.r)
        if destination is None:
            app.clipboard = (clip, False)
            app.props["cutcopymode"] = 1
            return True
        if not isinstance(destination, RangeObj):
            raise VBARuntimeError(13)
        destination._paste(clip)
        return True

    def g_cut(self, destination=None):
        app = self.app
        clip = app.book.capture(self.sheet, self.r)
        if destination is None:
            app.clipboard = (clip, True)
            app.props["cutcopymode"] = 2
            return True
        if not isinstance(destination, RangeObj):
            raise VBARuntimeError(13)
        destination._paste(clip, cut=True)
        return True

    def _paste(self, clip, cut: bool = False, values_only: bool = False, formats_only: bool = False):
        app = self.app
        app.begin()
        a = self.r
        src: Rect = clip["rect"]
        tile = a if (a.rows > 1 or a.cols > 1) and not (a.rows == MAX_ROW or a.cols == MAX_COL) else None
        if formats_only:
            for (dr, dc), (_, _, style) in clip["cells"].items():
                app.book.set_style(self.sheet, a.r1 + dr, a.c1 + dc, _style=copy(style))
            app.wrote = True
            return
        try:
            dest = app.book.paste(clip, self.sheet, a.r1, a.c1, cut=cut, values_only=values_only, tile_to=tile)
        except ValueError as e:
            raise VBARuntimeError(1004, str(e)) from None
        for r, c in dest.cells():
            app.touched(self.sheet, r, c)
        if cut:
            for r, c in src.cells():
                app.touched(clip["sheet"], r, c)
        app._index.clear()

    def g_pastespecial(self, paste=-4104, operation=-4142, skipblanks=False, transpose=False):
        app = self.app
        if app.clipboard is None:
            raise VBARuntimeError(1004, "PasteSpecial method of Range class failed")
        p = to_int(paste)
        if to_bool(transpose) or to_int(operation) != -4142:
            raise VBAUnsupported("PasteSpecial with Transpose or an operation")
        clip, cut = app.clipboard
        if p in (-4163, 12):
            self._paste(clip, values_only=True)
            if p == 12:
                for (dr, dc), (_, _, style) in clip["cells"].items():
                    r, c = self.r.r1 + dr, self.r.c1 + dc
                    cell = clip["sheet"].ws._cells.get((clip["rect"].r1 + dr, clip["rect"].c1 + dc))
                    if cell is not None:
                        app.book.set_style(self.sheet, r, c, number_format=cell.number_format)
        elif p == -4122:
            self._paste(clip, formats_only=True)
        else:
            self._paste(clip)
        return True

    def g_autofill(self, destination, type=0):
        if not isinstance(destination, RangeObj):
            raise VBARuntimeError(13)
        src, dst = self.r, destination.r
        app = self.app
        app.begin()
        if dst.c1 == src.c1 and dst.c2 == src.c2 and dst.r1 == src.r1 and dst.r2 >= src.r2:
            direction = "down"
        elif dst.r1 == src.r1 and dst.r2 == src.r2 and dst.c1 == src.c1 and dst.c2 >= src.c2:
            direction = "right"
        else:
            raise VBAUnsupported("AutoFill in this direction")
        book = app.book
        typ = to_int(type)
        n_src = src.rows if direction == "down" else src.cols
        lines = range(src.c1, src.c2 + 1) if direction == "down" else range(src.r1, src.r2 + 1)
        app.flush()
        for line in lines:
            def at(k):
                return (src.r1 + k, line) if direction == "down" else (line, src.c1 + k)

            vals = [book.get_value(self.sheet, *at(k)) for k in range(n_src)]
            numeric = all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in vals) and \
                not any(self.sheet.is_formula(*at(k)) for k in range(n_src))
            series = numeric and (n_src >= 2 or typ == 2) and typ != 1
            total = (dst.rows if direction == "down" else dst.cols)
            if series:
                if n_src >= 2:
                    step = (vals[-1] - vals[0]) / (n_src - 1)
                else:
                    step = 1
                for k in range(n_src, total):
                    v = vals[0] + step * k
                    if isinstance(v, float) and v.is_integer():
                        v = int(v)
                    r, c = (src.r1 + k, line) if direction == "down" else (line, src.c1 + k)
                    app.write_value(self.sheet, r, c, v)
                continue
            clip = book.capture(self.sheet, Rect(*at(0), *at(n_src - 1)))
            for k in range(n_src, total, n_src):
                r, c = (src.r1 + k, line) if direction == "down" else (line, src.c1 + k)
                book.paste(clip, self.sheet, r, c)
                for kk in range(n_src):
                    rr, cc = (r + kk, c) if direction == "down" else (r, c + kk)
                    app.touched(self.sheet, rr, cc)
        return True

    def g_filldown(self):
        self.app.begin()
        self.app.book.fill(self.sheet, self.r, "down")
        for r, c in self.r.cells():
            self.app.touched(self.sheet, r, c)

    def g_fillright(self):
        self.app.begin()
        self.app.book.fill(self.sheet, self.r, "right")
        for r, c in self.r.cells():
            self.app.touched(self.sheet, r, c)

    def g_calculate(self):
        self.app.flush()

    def g_find(self, what, after=None, lookin=None, lookat=None, searchorder=None, searchdirection=1,
               matchcase=False, matchbyte=None, searchformat=None):
        self.app._last_find = dict(what=what, lookin=lookin, lookat=lookat, searchorder=searchorder,
                                   matchcase=matchcase, rng=self)
        return self._find(what, after, lookin, lookat, searchorder, to_int(searchdirection) == 2,
                          to_bool(matchcase))

    def g_findnext(self, after=None):
        f = self.app._last_find
        if f is None:
            return NOTHING
        return f["rng"]._find(f["what"], after, f["lookin"], f["lookat"], f["searchorder"], False,
                              to_bool(f["matchcase"]))

    def g_findprevious(self, after=None):
        f = self.app._last_find
        if f is None:
            return NOTHING
        return f["rng"]._find(f["what"], after, f["lookin"], f["lookat"], f["searchorder"], True,
                              to_bool(f["matchcase"]))

    def _find(self, what, after, lookin, lookat, searchorder, backwards: bool, matchcase: bool):
        from ..format.numfmt import format_value

        app = self.app
        app.flush()
        book, sheet = app.book, self.sheet
        target = to_str(app.it.scalar(what))
        whole = lookat is not None and to_int(lookat) == 1
        formulas = lookin is not None and to_int(lookin) == -4123
        by_cols = searchorder is not None and to_int(searchorder) == 2
        if any(ch in target for ch in "*?"):
            rx = "".join(".*" if ch == "*" else "." if ch == "?" else re.escape(ch) for ch in target)
            pat = re.compile(rx if whole else ".*" + rx + ".*", 0 if matchcase else re.I | re.S)
        else:
            pat = None
        cand = []
        for (r, c), cell in sheet.ws._cells.items():
            if cell._value is not None and any(a.contains(r, c) for a in self.rects):
                cand.append((r, c))
        cand.sort(key=(lambda k: (k[1], k[0])) if by_cols else None)
        if backwards:
            cand.reverse()
        start = None
        if isinstance(after, RangeObj):
            start = (after.r.r1, after.r.c1)
        else:
            b = self.r
            start = (b.r2, b.c2) if backwards else (b.r1, b.c1)
        key = (lambda k: (k[1], k[0])) if by_cols else (lambda k: k)
        sk = key(start)
        if backwards:
            ordered = [k for k in cand if key(k) < sk] + [k for k in cand if key(k) >= sk]
        else:
            ordered = [k for k in cand if key(k) > sk] + [k for k in cand if key(k) <= sk]
        for r, c in ordered:
            if formulas:
                text = sheet.input_text(r, c)
            else:
                v = book.get_value(sheet, r, c)
                text = format_value(v, sheet.number_format(r, c), book.epoch1904)[0] if v is not None else ""
            if pat is not None:
                ok = pat.fullmatch(text) is not None
            elif whole:
                ok = text == target if matchcase else text.lower() == target.lower()
            else:
                ok = target in text if matchcase else target.lower() in text.lower()
            if ok:
                return self._new(Rect(r, c, r, c))
        return NOTHING

    def g_replace(self, what, replacement, lookat=2, searchorder=None, matchcase=False, *rest):
        app = self.app
        target = to_str(what)
        rep = to_str(replacement)
        whole = to_int(lookat) == 1
        flags = 0 if to_bool(matchcase) else re.I
        app.begin()
        found = False
        for (r, c), cell in list(self.sheet.ws._cells.items()):
            if cell._value is None or not any(a.contains(r, c) for a in self.rects):
                continue
            text = self.sheet.input_text(r, c)
            if whole:
                new = rep if (text == target if flags == 0 else text.lower() == target.lower()) else text
            else:
                new = re.sub(re.escape(target), lambda m: rep, text, flags=flags)
            if new != text:
                app.write_value(self.sheet, r, c, new)
                found = True
        return found

    def g_sort(self, key1=None, order1=1, key2=None, type=None, order2=1, key3=None, order3=1, header=2,
               ordercustom=None, matchcase=False, orientation=1, sortmethod=None, dataoption1=None,
               dataoption2=None, dataoption3=None):
        keys = []
        for k, o in ((key1, order1), (key2, order2), (key3, order3)):
            if k is None:
                continue
            if isinstance(k, str):
                k = self.app.range_of(self.sheet, k)
            if not isinstance(k, RangeObj):
                raise VBARuntimeError(13)
            keys.append((k.r.c1, to_int(o) == 2))
        rect = self.r
        if rect.rows * rect.cols == 1:
            rect = self.g_currentregion().r
        h = to_int(header)
        if h == 0:  # xlGuess
            first = [self.app.book.get_value(self.sheet, rect.r1, c) for c in range(rect.c1, rect.c2 + 1)]
            h = 1 if all(isinstance(v, str) for v in first if v is not None) and any(first) else 2
        sort_rows(self.app, self.sheet, rect, keys or [(rect.c1, False)], h == 1, to_bool(matchcase))
        return True

    def g_specialcells(self, type, value=None):
        t = to_int(type)
        app = self.app
        app.flush()
        sheet = self.sheet
        if t == 11:
            used = app.ws_obj(sheet).g_usedrange().r
            return self._new(Rect(used.r2, used.c2, used.r2, used.c2))
        rects = []
        bound = Rect(1, 1, MAX_ROW, MAX_COL) if self.g_count() == 1 else None
        area = [bound] if bound else self.rects
        if t in (2, -4123):
            for (r, c), cell in sorted(sheet.ws._cells.items()):
                if cell._value is None or not any(a.contains(r, c) for a in area):
                    continue
                isf = cell.data_type == "f"
                if (t == -4123) == isf:
                    if value is not None:
                        v = app.book.get_value(sheet, r, c)
                        kind = 16 if isinstance(v, ExcelError) else 4 if isinstance(v, bool) else \
                            1 if isinstance(v, (int, float)) else 2
                        if not to_int(value) & kind:
                            continue
                    rects.append(Rect(r, c, r, c))
        elif t == 4:
            used = app.ws_obj(sheet).g_usedrange().r
            for a in area:
                a2 = Rect(max(a.r1, used.r1), max(a.c1, used.c1), min(a.r2, used.r2), min(a.c2, used.c2))
                for r in range(a2.r1, a2.r2 + 1):
                    for c in range(a2.c1, a2.c2 + 1):
                        if app.book.get_value(sheet, r, c) is None:
                            rects.append(Rect(r, c, r, c))
        elif t == 12:
            for a in area:
                rows = [r for r in range(a.r1, min(a.r2, max(sheet.max_row, a.r1)) + 1) if not sheet.row_hidden(r)]
                for r in rows:
                    rects.append(Rect(r, a.c1, r, min(a.c2, max(sheet.max_col, a.c1))))
        else:
            raise VBAUnsupported(f"SpecialCells({t})")
        if not rects:
            raise VBARuntimeError(1004, "No cells were found.")
        return RangeObj(app, sheet, _merge_rects(rects))

    # ------------------------------------------------------------ formatting
    def g_font(self):
        return FontObj(self)

    def g_interior(self):
        return InteriorObj(self)

    def g_borders(self, index=None):
        return Sink("Borders")

    def _first_cell(self):
        a = self.r
        return self.sheet.ws._cells.get((a.r1, a.c1))

    def _style_cells(self):
        for a in self.rects:
            if a.rows * a.cols > 200000:
                a = self._clip(a)
            yield from a.cells()

    def _set_alignment(self, **kw):
        app = self.app
        app.begin()
        for r, c in self._style_cells():
            cell = app.book.writable_cell(self.sheet, r, c)
            if cell is None:
                continue
            al = copy(cell.alignment)
            for k, v in kw.items():
                setattr(al, k, v)
            app.book.set_style(self.sheet, r, c, alignment=al)
        app.wrote = True

    def g_horizontalalignment(self):
        cell = self._first_cell()
        h = cell.alignment.horizontal if cell is not None else None
        return {None: 1, "general": 1, "left": -4131, "center": -4108, "right": -4152, "fill": 5,
                "justify": -4130, "centerContinuous": 7, "distributed": -4117}.get(h, 1)

    def s_horizontalalignment(self, value):
        v = to_int(value)
        h = {1: None, -4131: "left", -4108: "center", -4152: "right", 5: "fill", -4130: "justify",
             7: "centerContinuous", -4117: "distributed"}.get(v)
        self._set_alignment(horizontal=h)

    def g_verticalalignment(self):
        cell = self._first_cell()
        v = cell.alignment.vertical if cell is not None else None
        return {None: -4107, "bottom": -4107, "top": -4160, "center": -4108, "justify": -4130,
                "distributed": -4117}.get(v, -4107)

    def s_verticalalignment(self, value):
        v = {-4107: "bottom", -4160: "top", -4108: "center", -4130: "justify", -4117: "distributed"}.get(
            to_int(value))
        self._set_alignment(vertical=v)

    def g_wraptext(self):
        cell = self._first_cell()
        return bool(cell is not None and cell.alignment.wrap_text)

    def s_wraptext(self, value):
        self._set_alignment(wrap_text=to_bool(value))

    def g_indentlevel(self):
        cell = self._first_cell()
        return int(cell.alignment.indent or 0) if cell is not None else 0

    def s_indentlevel(self, value):
        self._set_alignment(indent=to_int(value))

    def g_shrinktofit(self):
        cell = self._first_cell()
        return bool(cell is not None and cell.alignment.shrink_to_fit)

    def s_shrinktofit(self, value):
        self._set_alignment(shrink_to_fit=to_bool(value))

    def g_orientation(self):
        cell = self._first_cell()
        return int(cell.alignment.text_rotation or 0) if cell is not None else 0

    def s_orientation(self, value):
        v = to_int(value)
        self._set_alignment(text_rotation={-4128: 0, -4171: 90, -4170: 180, -4166: 255}.get(v, max(-90, min(90, v)) % 180))

    def s_addindent(self, value):
        return None

    def s_readingorder(self, value):
        return None

    def g_columnwidth(self):
        w = {self.sheet.col_width(c)[0] for c in range(self.r.c1, min(self.r.c2, self.r.c1 + 1000) + 1)}
        return w.pop() if len(w) == 1 else NULL

    def s_columnwidth(self, value):
        app = self.app
        app.begin()
        w = to_float(value)
        for a in self.rects:
            for c in range(a.c1, min(a.c2, a.c1 + 2000) + 1):
                app.book.set_col_width(self.sheet, c, w)
        app.layout_changed = app.wrote = True

    def g_rowheight(self):
        h = self.sheet.ws.row_dimensions[self.r.r1].height
        return 15.0 if h is None else h

    def s_rowheight(self, value):
        self.app.begin()
        for a in self.rects:
            for r in range(a.r1, min(a.r2, a.r1 + 100000) + 1):
                self.sheet.ws.row_dimensions[r].height = to_float(value)
        self.app.book.modified = True
        self.app.wrote = True

    def g_hidden(self):
        a = self.r
        if self.mode == "cols" or (a.r1 == 1 and a.r2 == MAX_ROW):
            return all(self.sheet.col_width(c)[1] for c in range(a.c1, min(a.c2, a.c1 + 1000) + 1))
        return all(self.sheet.row_hidden(r) for r in range(a.r1, min(a.r2, a.r1 + 100000) + 1))

    def s_hidden(self, value):
        from ..model.undo import UndoEntry

        app = self.app
        hidden = to_bool(value)
        app.begin()
        a = self.r
        if self.mode == "cols" or (a.r1 == 1 and a.r2 == MAX_ROW):
            for c in range(a.c1, min(a.c2, a.c1 + 2000) + 1):
                app.book.set_col_width(self.sheet, c, None, hidden=hidden)
        elif self.mode == "rows" or (a.c1 == 1 and a.c2 == MAX_COL):
            sheet = self.sheet
            rows = list(range(a.r1, min(a.r2, a.r1 + 100000) + 1))
            prev = {r: sheet.row_hidden(r) for r in rows}
            new = {r: hidden for r in rows}

            def apply(state):
                for r, h in state.items():
                    sheet.ws.row_dimensions[r].hidden = h
                sheet.invalidate_layout()
                app.book.modified = True

            apply(new)
            app.book.undo.push(UndoEntry("Hide rows", lambda: apply(prev), lambda: apply(new)))
        else:
            raise VBARuntimeError(1004, "Unable to set the Hidden property of the Range class")
        app.layout_changed = app.wrote = True

    def g_autofit(self):
        return True

    def g_locked(self):
        cell = self._first_cell()
        return bool(cell is None or cell.protection.locked)

    def s_locked(self, value):
        return None

    def s_formulahidden(self, value):
        return None

    def g_style(self):
        return Sink("Style")

    def s_style(self, value):
        return None

    def g_validation(self):
        return Sink("Validation")

    def g_formatconditions(self):
        return Sink("FormatConditions")

    def g_comment(self):
        return NOTHING

    def g_hyperlinks(self):
        return Sink("Hyperlinks")

    def g_characters(self, start=None, length=None):
        return Sink("Characters")

    def g_name(self):
        return Sink("Name")

    def s_name(self, value):
        NamesColl(self.app).g_add(name=value, refersto=self)

    def g_hasarray(self):
        return self.app.book.array_part(self.sheet, self.r.r1, self.r.c1) is not None

    def g_hasspill(self):
        return self.app.book.spill_ref(self.sheet, self.r.r1, self.r.c1) is not None

    def g_dependents(self):
        raise VBAUnsupported("Range.Dependents")

    g_precedents = g_dependents
    g_directdependents = g_dependents
    g_directprecedents = g_dependents


def _merge_rects(rects: list) -> list:
    """Join single-cell rectangles into runs along rows."""
    out = []
    for r in rects:
        if out and out[-1].r1 == r.r1 and out[-1].r2 == r.r2 and out[-1].c2 + 1 == r.c1:
            out[-1] = Rect(r.r1, out[-1].c1, r.r2, r.c2)
        else:
            out.append(r)
    return out


def _end(filled: list, pos: int, d: int, limit: int) -> int:
    """Ctrl+arrow along one line: filled is the sorted positions holding values."""
    i = bisect.bisect_left(filled, pos)
    here = i < len(filled) and filled[i] == pos
    nxt = pos + d
    if nxt < 1 or nxt > limit:
        return pos
    j = bisect.bisect_left(filled, nxt)
    nxt_filled = j < len(filled) and filled[j] == nxt
    if here and nxt_filled:
        k = j
        while 0 <= k + d < len(filled) and filled[k + d] == filled[k] + d:
            k += d
        return filled[k]
    if d > 0:
        k = bisect.bisect_right(filled, pos)
        return filled[k] if k < len(filled) else limit
    k = bisect.bisect_left(filled, pos) - 1
    return filled[k] if k >= 0 else 1


def _address(a: Rect, ra: bool, ca: bool, r1c1: bool, rel) -> str:
    if r1c1:
        def rr(r):
            return f"R{r}" if ra else f"R[{r - (rel.r.r1 if isinstance(rel, RangeObj) else 1)}]"

        def cc(c):
            return f"C{c}" if ca else f"C[{c - (rel.r.c1 if isinstance(rel, RangeObj) else 1)}]"

        one = rr(a.r1) + cc(a.c1)
        return one if a.rows == 1 and a.cols == 1 else one + ":" + rr(a.r2) + cc(a.c2)
    R = "$" if ra else ""
    C = "$" if ca else ""
    if a.c1 == 1 and a.c2 == MAX_COL:
        return f"{R}{a.r1}:{R}{a.r2}"
    if a.r1 == 1 and a.r2 == MAX_ROW:
        return f"{C}{col_letter(a.c1)}:{C}{col_letter(a.c2)}"
    one = f"{C}{col_letter(a.c1)}{R}{a.r1}"
    if a.rows == 1 and a.cols == 1:
        return one
    return f"{one}:{C}{col_letter(a.c2)}{R}{a.r2}"


class AreasColl(XLObject):
    vba_typename = "Areas"
    default_member = "item"

    def __init__(self, rng):
        self.rng = rng

    def g_count(self):
        return len(self.rng.rects)

    def g_item(self, index):
        i = to_int(index)
        if not 1 <= i <= len(self.rng.rects):
            raise VBARuntimeError(9)
        return RangeObj(self.rng.app, self.rng.sheet, [self.rng.rects[i - 1]])

    def vba_iter(self):
        return iter([RangeObj(self.rng.app, self.rng.sheet, [r]) for r in self.rng.rects])


class FontObj(XLObject):
    vba_typename = "Font"

    def __init__(self, rng: RangeObj):
        self.rng = rng

    def _font(self):
        cell = self.rng._first_cell()
        return cell.font if cell is not None else None

    def _set(self, **kw):
        rng = self.rng
        app = rng.app
        app.begin()
        for r, c in rng._style_cells():
            cell = app.book.writable_cell(rng.sheet, r, c)
            if cell is None:
                continue
            font = copy(cell.font)
            for k, v in kw.items():
                setattr(font, k, v)
            app.book.set_style(rng.sheet, r, c, font=font)
        app.wrote = True

    def g_bold(self):
        f = self._font()
        return bool(f is not None and f.b)

    def s_bold(self, value):
        self._set(b=to_bool(value))

    def g_italic(self):
        f = self._font()
        return bool(f is not None and f.i)

    def s_italic(self, value):
        self._set(i=to_bool(value))

    def g_underline(self):
        f = self._font()
        u = f.u if f is not None else None
        return {None: -4142, "single": 2, "double": -4119}.get(u, 2)

    def s_underline(self, value):
        if isinstance(value, bool):
            u = "single" if value else None
        else:
            u = {2: "single", -4119: "double", -4142: None, 0: None, 4: "singleAccounting",
                 5: "doubleAccounting"}.get(to_int(value), "single")
        self._set(u=u)

    def g_strikethrough(self):
        f = self._font()
        return bool(f is not None and f.strike)

    def s_strikethrough(self, value):
        self._set(strike=to_bool(value))

    def g_size(self):
        f = self._font()
        return float(f.sz) if f is not None and f.sz else 11.0

    def s_size(self, value):
        self._set(sz=to_float(value))

    def g_name(self):
        f = self._font()
        return f.name if f is not None and f.name else "Calibri"

    def s_name(self, value):
        self._set(name=to_str(value))

    def g_color(self):
        f = self._font()
        return hex_to_bgr(_color_hex(f.color)) if f is not None else 0

    def s_color(self, value):
        self._set(color="FF" + bgr_to_hex(value))

    def g_colorindex(self):
        f = self._font()
        h = _color_hex(f.color) if f is not None else None
        if h is None:
            return -4105
        try:
            return PALETTE.index(h.upper()) + 1
        except ValueError:
            return -4105

    def s_colorindex(self, value):
        v = to_int(value)
        if v in (-4105, -4142, 0):
            self._set(color=None)
        elif 1 <= v <= 56:
            self._set(color="FF" + PALETTE[v - 1])
        else:
            raise VBARuntimeError(1004, "Unable to set the ColorIndex property of the Font class")

    def g_fontstyle(self):
        b, i = self.g_bold(), self.g_italic()
        return "Bold Italic" if b and i else "Bold" if b else "Italic" if i else "Regular"

    def s_fontstyle(self, value):
        s = to_str(value).lower()
        self._set(b="bold" in s, i="italic" in s)

    def vba_let(self, name, args, kwargs, value, is_set=False):
        if name.lower() in ("themecolor", "tintandshade", "themefont", "superscript", "subscript", "outlinefont",
                            "shadow"):
            return
        super().vba_let(name, args, kwargs, value, is_set)

    def vba_get(self, name, args, kwargs):
        if name.lower() in ("themecolor", "tintandshade", "themefont"):
            return 0
        return super().vba_get(name, args, kwargs)


class InteriorObj(XLObject):
    vba_typename = "Interior"

    def __init__(self, rng: RangeObj):
        self.rng = rng

    def _fill_hex(self):
        cell = self.rng._first_cell()
        if cell is None or cell.fill is None or cell.fill.fill_type != "solid":
            return None
        return _color_hex(cell.fill.fgColor)

    def _set(self, rgb):
        from openpyxl.styles import PatternFill

        rng = self.rng
        app = rng.app
        app.begin()
        fill = PatternFill() if rgb is None else PatternFill("solid", fgColor="FF" + rgb)
        for r, c in rng._style_cells():
            if app.book.writable_cell(rng.sheet, r, c) is not None:
                app.book.set_style(rng.sheet, r, c, fill=copy(fill))
        app.wrote = True

    def g_color(self):
        h = self._fill_hex()
        return 16777215 if h is None else hex_to_bgr(h)

    def s_color(self, value):
        self._set(bgr_to_hex(value))

    def g_colorindex(self):
        h = self._fill_hex()
        if h is None:
            return -4142
        try:
            return PALETTE.index(h.upper()) + 1
        except ValueError:
            return -4142

    def s_colorindex(self, value):
        v = to_int(value)
        if v in (-4142, -4105, 0):
            self._set(None)
        elif 1 <= v <= 56:
            self._set(PALETTE[v - 1])
        else:
            raise VBARuntimeError(1004, "Unable to set the ColorIndex property of the Interior class")

    def g_pattern(self):
        return 1 if self._fill_hex() is not None else -4142

    def s_pattern(self, value):
        if to_int(value) == -4142:
            self._set(None)

    def vba_let(self, name, args, kwargs, value, is_set=False):
        if name.lower() in ("themecolor", "tintandshade", "patterncolorindex", "patterncolor",
                            "patterntintandshade", "patternthemecolor"):
            return
        super().vba_let(name, args, kwargs, value, is_set)

    def vba_get(self, name, args, kwargs):
        if name.lower() in ("themecolor", "tintandshade", "patterncolorindex", "patterncolor"):
            return 0
        return super().vba_get(name, args, kwargs)


# ---------------------------------------------------------------------- sorting


def sort_rows(app: Application, sheet, rect: Rect, keys: list, header: bool, matchcase: bool):
    """Sort the rows of rect by (column, descending) keys, keeping formulas pointing the same way."""
    import functools

    from ..formula.values import compare
    from ..model.workbook import _formula_text

    book = app.book
    app.flush()
    body = Rect(rect.r1 + (1 if header else 0), rect.c1, rect.r2, rect.c2)
    body = book.clip(sheet, body)
    if body.rows < 2:
        return
    rows = []
    for r in range(body.r1, body.r2 + 1):
        ks = [book.get_value(sheet, r, c) for c, _ in keys]
        if not matchcase:
            ks = [k.lower() if isinstance(k, str) else k for k in ks]
        snaps = []
        for c in range(body.c1, body.c2 + 1):
            cell = sheet.ws._cells.get((r, c))
            snaps.append(None if cell is None else (cell._value, cell.data_type, copy(cell._style)))
        rows.append((ks, r, snaps))

    def cmp1(ka, kb, desc):
        if ka is None or ka == "":
            return 0 if (kb is None or kb == "") else 1
        if kb is None or kb == "":
            return -1
        if isinstance(ka, ExcelError) or isinstance(kb, ExcelError):
            return isinstance(ka, ExcelError) - isinstance(kb, ExcelError)
        c = compare(ka, kb)
        return -c if desc else c

    def cmp(a, b):
        for (ka, kb, (_, desc)) in zip(a[0], b[0], keys):
            c = cmp1(ka, kb, desc)
            if c:
                return c
        return 0

    ordered = sorted(rows, key=functools.cmp_to_key(cmp))
    app.begin()
    for i, (_, src_r, snaps) in enumerate(ordered):
        r = body.r1 + i
        for j, snap in enumerate(snaps):
            c = body.c1 + j
            if snap is None:
                book.set_raw(sheet, r, c, None)
            else:
                value, dtype, style = snap
                if dtype == "f" and value is not None:
                    book.set_raw(sheet, r, c, translate(_formula_text(value), r - src_r, 0))
                else:
                    book.set_raw(sheet, r, c, value, dtype if dtype in ("s", "e") else None)
                book.set_style(sheet, r, c, _style=copy(style))
            app.touched(sheet, r, c)


class SortObj(XLObject):
    """Worksheet.Sort: .SortFields.Add Key:=..., .SetRange ..., .Header = xlYes, .Apply"""

    vba_typename = "Sort"

    def __init__(self, ws: WorksheetObj):
        self.ws = ws
        self.fields = SortFields()
        self.rng = None
        self.header = 2
        self.matchcase = False

    def g_sortfields(self):
        return self.fields

    def g_setrange(self, rng):
        self.rng = rng

    def g_header(self):
        return self.header

    def s_header(self, value):
        self.header = to_int(value)

    def g_matchcase(self):
        return self.matchcase

    def s_matchcase(self, value):
        self.matchcase = to_bool(value)

    def s_orientation(self, value):
        if to_int(value) != 1:
            raise VBAUnsupported("Sorting left to right")

    def s_sortmethod(self, value):
        return None

    def g_apply(self):
        if not isinstance(self.rng, RangeObj):
            raise VBARuntimeError(1004, "The sort reference is not valid.")
        rect = self.rng.r
        keys = [(k.r.c1, desc) for k, desc in self.fields.items] or [(rect.c1, False)]
        h = self.header
        if h == 0:
            first = [self.ws.app.book.get_value(self.ws.sheet, rect.r1, c) for c in range(rect.c1, rect.c2 + 1)]
            h = 1 if all(isinstance(v, str) for v in first if v is not None) and any(first) else 2
        sort_rows(self.ws.app, self.rng.sheet, rect, keys, h == 1, self.matchcase)


class SortFields(XLObject):
    vba_typename = "SortFields"

    def __init__(self):
        self.items = []

    def g_clear(self):
        self.items = []

    def g_add(self, key, sorton=None, order=1, customorder=None, dataoption=None):
        if not isinstance(key, RangeObj):
            raise VBARuntimeError(13)
        self.items.append((key, to_int(order) == 2))
        return Sink("SortField")

    g_add2 = g_add

    def g_count(self):
        return len(self.items)


# ---------------------------------------------------------------------- R1C1


_R1C1_RE = re.compile(r"(?<![A-Za-z0-9_.\]])R(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?(?![A-Za-z0-9_(\[])", re.I)
_R1C1_LINE_RE = re.compile(r"(?<![A-Za-z0-9_.\]])([RC])(\[-?\d+\]|\d+)?:([RC])(\[-?\d+\]|\d+)?(?![A-Za-z0-9_(\[])",
                           re.I)


def _rc_part(spec, cur):
    if not spec:
        return cur, False
    if spec.startswith("["):
        return cur + int(spec[1:-1]), False
    return int(spec), True


def r1c1_to_a1(formula: str, r: int, c: int) -> str:
    """Convert an R1C1 formula for the cell (r, c) to A1 notation."""
    out = []
    parts = re.split(r'("(?:[^"]|"")*")', formula)
    for i, part in enumerate(parts):
        if i % 2:
            out.append(part)
            continue

        def line(m):
            k1, s1, k2, s2 = m.group(1).upper(), m.group(2), m.group(3).upper(), m.group(4)
            if k1 != k2:
                return m.group(0)
            if k1 == "R":
                a, aa = _rc_part(s1, r)
                b, ab = _rc_part(s2, r)
                return f"{'$' if aa else ''}{a}:{'$' if ab else ''}{b}"
            a, aa = _rc_part(s1, c)
            b, ab = _rc_part(s2, c)
            return f"{'$' if aa else ''}{col_letter(a)}:{'$' if ab else ''}{col_letter(b)}"

        def cell(m):
            rr, ar = _rc_part(m.group(1), r)
            cc, ac = _rc_part(m.group(2), c)
            if rr < 1 or cc < 1 or rr > MAX_ROW or cc > MAX_COL:
                return "#REF!"
            return f"{'$' if ac else ''}{col_letter(cc)}{'$' if ar else ''}{rr}"

        part = _R1C1_LINE_RE.sub(line, part)
        part = _R1C1_RE.sub(cell, part)
        out.append(part)
    return "".join(out)


def a1_to_r1c1(formula: str, r: int, c: int) -> str:
    def rr(v, ab):
        return f"R{v}" if ab else ("R" if v == r else f"R[{v - r}]")

    def cc(v, ab):
        return f"C{v}" if ab else ("C" if v == c else f"C[{v - c}]")

    def fn(t):
        if t.kind != REFT:
            return None
        info = t.ref
        p = info.sheet_raw or ""
        if info.kind == "cell":
            return p + rr(info.r1, info.ar1) + cc(info.c1, info.ac1)
        if info.kind == "range":
            return p + rr(info.r1, info.ar1) + cc(info.c1, info.ac1) + ":" + rr(info.r2, info.ar2) + cc(info.c2, info.ac2)
        if info.kind == "col":
            return p + cc(info.c1, info.ac1) + ":" + cc(info.c2, info.ac2)
        return p + rr(info.r1, info.ar1) + ":" + rr(info.r2, info.ar2)

    return rewrite_tokens(formula, fn)


__all__ = ["Application", "ExcelGlobals", "XL_CONSTANTS", "RangeObj", "WorksheetObj", "WorkbookObj", "Sink",
           "call_bound", "time"]
