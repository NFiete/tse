"""VBA support: read the macros in .xlsm files, run Sub procedures and calculate user-defined
functions (Function procedures used in formulas).

The interpreter is sandboxed: there is no file, shell, registry, network or Windows API access,
so running a workbook's macros can only change the workbook itself."""
from __future__ import annotations

import time
import zipfile
from dataclasses import dataclass, field

from . import parser as P
from .errors import VBACancelled, VBAEnd, VBARuntimeError, VBASyntaxError, VBAUnsupported
from .excel import XL_CONSTANTS, Application, ExcelGlobals, RangeObj
from .interp import Interpreter
from .lib import CONSTANTS, VBALib
from .objects import VObject
from .project import ModuleSource, VBAProjectError, read_project
from .values import EMPTY, MISSING, NOTHING, NULL, VBAArray, VDate, VErr

__all__ = ["VBAProject", "MacroResult", "Host", "load_from_xlsm", "VBAProjectError", "VBASyntaxError"]

UDF_SECONDS = 10.0  # a user-defined function that runs longer than this gives #VALUE!


class Host:
    """What VBA needs from the user interface. The default answers every MsgBox with OK."""

    cancelled = False

    def msgbox(self, prompt: str, buttons: int, title: str) -> int:
        return 1

    def inputbox(self, prompt: str, title: str, default: str) -> str | None:
        return None

    def debug_print(self, text: str):
        pass

    def status(self, text: str):
        pass

    def save(self):
        raise VBAUnsupported("Saving from a macro")


@dataclass
class MacroResult:
    ok: bool
    error: str | None = None  # "Run-time error '13': Type mismatch"
    where: tuple | None = None  # (module, procedure, line)
    sheet: object = None  # the active sheet when the macro finished
    selection: list = field(default_factory=list)  # Rects
    active: tuple | None = None
    layout_changed: bool = False
    changed: bool = False
    debug: list = field(default_factory=list)
    cancelled: bool = False


@dataclass
class Macro:
    name: str  # as shown and as accepted by run_macro ("Main" or "Sheet1.Main")
    module: str
    proc: object


class _AppProxy(VObject):
    """'Application' in VBA code: the Application of the session that is running."""

    vba_typename = "Application"

    def __init__(self, project):
        self._p = project

    def _app(self):
        if not self._p.sessions:
            raise VBARuntimeError(91)
        return self._p.sessions[-1]

    def vba_get(self, name, args, kwargs):
        return self._app().vba_get(name, args, kwargs)

    def vba_let(self, name, args, kwargs, value, is_set=False):
        self._app().vba_let(name, args, kwargs, value, is_set)

    def vba_default_get(self, args, kwargs):
        return self._app().g_name()


class VBAProject:
    def __init__(self, sources: list[ModuleSource], name: str = "VBAProject"):
        self.sources = sources
        mods = []
        for src in sources:
            kind = src.kind if src.kind in ("standard", "class", "document") else "form"
            m = P.parse_module(src.name, src.code, kind)
            m.attributes = dict(src.attributes)
            mods.append(m)
        self.modules = mods
        self.interp = it = Interpreter(mods, name)
        self.sessions: list[Application] = []
        self.lib = VBALib(it)
        it.add_library("vba", self.lib)
        it.constants.update(CONSTANTS)
        it.constants.update(XL_CONSTANTS)
        proxy = _AppProxy(self)
        it.lib_by_name["application"] = proxy
        it.lib_by_name["excel"] = proxy
        it.add_library(None, ExcelGlobals(proxy._app))
        self.lib.wsf = lambda fname, args: proxy._app().worksheet_function(fname, args, {}, False)
        self._udfs = {}
        for m in mods:
            if m.kind != "standard" or m.option_private:
                continue
            for low, procs in m.procs.items():
                for p in procs:
                    if p.kind == "function" and not p.private:
                        self._udfs.setdefault(low.upper(), p)

    # ------------------------------------------------------------ information
    @property
    def errors(self) -> list[str]:
        return [f"{m.name}: {e}" for m in self.modules for e in m.errors]

    def has_udf(self, name: str) -> bool:
        return name.upper() in self._udfs

    def is_volatile(self, name: str) -> bool:
        p = self._udfs.get(name.upper())
        return p is not None and p.volatile

    def macros(self) -> list[Macro]:
        """Public Subs without parameters, as Excel's Macros dialog lists them."""
        out = []
        counts: dict = {}
        for m in self.modules:
            if m.kind not in ("standard", "document"):
                continue
            for procs in m.procs.values():
                for p in procs:
                    if p.kind == "sub" and not p.private and not p.params:
                        out.append((m, p))
                        counts[p.name.lower()] = counts.get(p.name.lower(), 0) + 1
        res = []
        for m, p in out:
            qualified = m.kind == "document" or counts[p.name.lower()] > 1
            res.append(Macro(f"{m.name}.{p.name}" if qualified else p.name, m.name, p))
        return res

    def module_source(self, name: str) -> str | None:
        for s in self.sources:
            if s.name.lower() == name.lower():
                return s.code
        return None

    # ------------------------------------------------------------ sessions
    def _open(self, book, host, sheet=None, selection=None, active=None, caller=None, label="Run macro"):
        app = Application(self.interp, book, host, sheet, selection, active, caller, label)
        self.sessions.append(app)
        it = self.interp
        it.bind()
        # document modules stand for the workbook and its sheets (Sheet1.Range, ThisWorkbook.Name)
        by_code = {}
        for s in book.sheets:
            code = getattr(s.ws.sheet_properties, "codeName", None)
            if code:
                by_code[code.lower()] = s
        for low, inst in it.instances.items():
            m = inst.module
            if m.kind != "document":
                continue
            base = m.attributes.get("VB_Base", "")
            if "00020819" in base or (not base and low == "thisworkbook"):
                inst.target = app.wb_obj()
                continue
            s = by_code.get(low) or book.sheet_by_name(m.name)
            inst.target = app.ws_obj(s) if s is not None else None
        return app

    def _close(self, app):
        if self.sessions and self.sessions[-1] is app:
            self.sessions.pop()
        prev = self.sessions[-1] if self.sessions else None
        for inst in self.interp.instances.values():
            if inst.module.kind == "document" and inst.target is not None:
                if prev is None:
                    inst.target = None
                elif hasattr(inst.target, "sheet"):
                    inst.target = prev.ws_obj(inst.target.sheet)
                else:
                    inst.target = prev.wb_obj()

    def run_macro(self, name: str, book, host: Host | None = None, sheet=None, selection=None,
                  active=None) -> MacroResult:
        """Run a Sub (by name, or Module.Name) against the workbook as one undoable step."""
        it = self.interp
        p, inst = it.find_proc(name)
        if p is None:
            return MacroResult(False, f"Macro '{name}' not found")
        host = host or Host()
        app = self._open(book, host, sheet, selection, active, label=f"Run macro {p.name}")
        saved = (it.host, it.cancel, it.deadline)
        it.host = host
        it.cancel = lambda: host.cancelled
        it.deadline = None
        it.debug_lines = []
        res = MacroResult(True)
        try:
            it.run(p, inst, [])
        except VBAEnd:
            pass
        except VBACancelled:
            res = MacroResult(False, "Code execution has been interrupted", cancelled=True)
        except VBARuntimeError as e:
            res = MacroResult(False, f"Run-time error '{e.number}': {e.description}", e.where)
        except RecursionError:
            res = MacroResult(False, "Run-time error '28': Out of stack space")
        except Exception as e:  # noqa: BLE001  (a bug in tse's VBA: report it, keep the app alive)
            res = MacroResult(False, f"Internal error in tse's VBA: {type(e).__name__}: {e}")
        finally:
            try:
                app.finish()
            finally:
                it.host, it.cancel, it.deadline = saved
                self._close(app)
        rects, act = app.selections.get(app.active_sheet, ([], None))
        res.sheet = app.active_sheet
        res.selection = list(rects)
        res.active = act
        res.layout_changed = app.layout_changed
        res.changed = app.wrote
        res.debug = list(it.debug_lines)
        return res

    def call_udf(self, name: str, args: list, ctx):
        """Evaluate a user-defined function for a formula. Raises Unsupported (keep Excel's saved
        value) when the code uses something tse can't run."""
        from ..formula.errors import VALUE, Unsupported

        p = self._udfs.get(name.upper())
        if p is None:
            raise Unsupported(name)
        it = self.interp
        inst = it.instances.get(p.module.name.lower()) if it.bound else None
        app = self._open(ctx.engine, None, caller=(ctx.sheet, ctx.row, ctx.col))
        if inst is None:
            inst = it.instances.get(p.module.name.lower())
        saved = (it.host, it.cancel, it.deadline, it.err.number, it.err.description, it.err.source)
        it.host = None
        if it.deadline is None:
            it.deadline = time.monotonic() + UDF_SECONDS
        try:
            vargs = [self._udf_arg(app, a) for a in args]
            v = it.run(p, inst, vargs)
            return self._udf_result(app, v)
        except VBAUnsupported as e:
            raise Unsupported(str(e)) from None
        except (VBARuntimeError, VBAEnd, VBACancelled, RecursionError):
            return VALUE
        finally:
            it.host, it.cancel, it.deadline = saved[0], saved[1], saved[2]
            it.err.number, it.err.description, it.err.source = saved[3], saved[4], saved[5]
            self._close(app)

    @staticmethod
    def _udf_arg(app, a):
        from ..formula.errors import ExcelError
        from ..formula.values import MISSING as XL_MISSING, Array, RefValue
        from ..model.refs import Rect

        if isinstance(a, RefValue):
            return RangeObj(app, a.sheet, [Rect(a.r1, a.c1, a.r2, a.c2)])
        if isinstance(a, Array):
            rows = [[VBAProject._udf_arg(app, x) for x in row] for row in a.rows]
            if len(rows) == 1:
                return VBAArray.from_list(rows[0], 1)
            return VBAArray.from_rows(rows, 1)
        if a is XL_MISSING:
            return MISSING
        if a is None:
            return EMPTY
        if isinstance(a, ExcelError):
            return app.to_vba(a, None, 0, 0)
        if isinstance(a, (bool, int, float, str)):
            return a
        return VErr(2015)

    @staticmethod
    def _udf_result(app, v):
        from ..formula.errors import ERROR_CODES, VALUE
        from ..formula.values import Array, RefValue
        from .excel import ERR_CODES

        if isinstance(v, RangeObj):
            a = v.rects[0]
            return RefValue(v.sheet, a.r1, a.c1, a.r2, a.c2)
        if isinstance(v, VObject):
            try:
                v = app.it.scalar(v)
            except VBARuntimeError:
                return VALUE
        if isinstance(v, VBAArray):
            if v.bounds is None:
                return VALUE
            return Array([[VBAProject._udf_result(app, x) for x in row] for row in v.rows()])
        if isinstance(v, VDate):
            x = float(v)
            if app.book.epoch1904:
                return x - 1462
            return x - 1 if 0 < x < 61 else x
        if v is EMPTY or v is MISSING:
            return 0
        if isinstance(v, VErr):
            return ERROR_CODES.get(ERR_CODES.get(v.number, "#VALUE!"), VALUE)
        if v is NULL or v is NOTHING:
            return VALUE
        if isinstance(v, (bool, int, float, str)):
            return v
        return VALUE


def load_from_xlsm(path: str) -> VBAProject | None:
    """The VBA project of an .xlsm/.xltm file, or None if it has none. Raises VBAProjectError."""
    try:
        with zipfile.ZipFile(path) as z:
            names = [n for n in z.namelist() if n.lower().endswith("vbaproject.bin")]
            if not names:
                return None
            data = z.read(names[0])
    except (OSError, zipfile.BadZipFile) as e:
        raise VBAProjectError(str(e)) from e
    return VBAProject(read_project(data))
