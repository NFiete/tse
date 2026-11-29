"""Tree-walking interpreter for parsed VBA modules."""
from __future__ import annotations

import time

from . import parser as P
from .errors import VBACancelled, VBAEnd, VBARuntimeError, VBAUnsupported
from .objects import Collection, Dictionary, ErrObject, VObject, call_bound, index_value
from .values import (
    EMPTY, FLOAT_TYPES, INT_TYPES, MISSING, NOTHING, NULL, VBAArray, VDate, VRecord, coerce, compare,
    copy_value, default_for, like, op_add, op_concat, op_div, op_idiv, op_logic, op_mod, op_mul, op_neg,
    op_not, op_pow, op_sub, parse_date, to_bool, to_int, to_str, type_name,
)

SCALAR_TYPES = set(INT_TYPES) | FLOAT_TYPES | {"string", "boolean", "date"}
MAX_DEPTH = 1000


# ---------------------------------------------------------------------- references


class Slot:
    """A variable."""

    __slots__ = ("value", "type", "strlen", "new_cls", "const")

    def __init__(self, value=EMPTY, typ: str | None = None, strlen: int | None = None):
        self.value = value
        self.type = typ if typ in SCALAR_TYPES else None
        self.strlen = strlen
        self.new_cls = None  # "Dim x As New Foo": created on first use
        self.const = False

    def get(self):
        return self.value

    def set(self, v):
        if self.const:
            raise VBARuntimeError(17, "Can't assign to a constant")
        t = self.type
        if t is not None:
            v = coerce(v, t)
            if self.strlen is not None:
                v = v[:self.strlen].ljust(self.strlen)
        self.value = v


class ElemRef:
    __slots__ = ("arr", "idxs")

    def __init__(self, arr: VBAArray, idxs: list):
        self.arr, self.idxs = arr, idxs

    def get(self):
        return self.arr.get(self.idxs)

    def set(self, v):
        self.arr.set(self.idxs, v)


class FieldRef:
    __slots__ = ("rec", "name", "interp")

    def __init__(self, rec: VRecord, name: str, interp):
        self.rec, self.name, self.interp = rec, name, interp

    def get(self):
        return self.rec.fields[self.name]

    def set(self, v):
        self.interp.set_field(self.rec, self.name, v)


class ProcRef:
    __slots__ = ("procs", "inst")

    def __init__(self, procs: list, inst):
        self.procs, self.inst = procs, inst

    def find(self, kind: str | None):
        for p in self.procs:
            if kind is None or p.kind == kind or (kind == "get" and p.kind in ("function", "sub")):
                return p
        return None


class Builtin:
    """A member of a library object found by an unqualified name (MsgBox, Range, ActiveSheet...)."""

    __slots__ = ("obj", "name")

    def __init__(self, obj, name: str):
        self.obj, self.name = obj, name


# ---------------------------------------------------------------------- control flow


class ExitSignal(Exception):
    def __init__(self, kind: str):
        self.kind = kind


class GotoSignal(Exception):
    def __init__(self, label: str):
        self.label = label


class ResumeSignal(Exception):
    def __init__(self, mode: str, label: str | None = None):
        self.mode, self.label = mode, label


# ---------------------------------------------------------------------- module instances


class ModuleInstance(VObject):
    """A module's variables: one for each standard/document module, one per object of a class."""

    def __init__(self, interp, module: P.Module):
        self.interp = interp
        self.module = module
        self.vars: dict[str, Slot] = {}
        self.statics: dict = {}
        self.target = None  # the Worksheet/Workbook object of a document module
        self.terminated = False
        self.vba_typename = module.name

    def init_vars(self):
        it = self.interp
        for name, typ, expr, private in self.module.consts:
            s = Slot(EMPTY)
            s.value = coerce(it.const_eval(expr, self), typ)
            s.const = True
            self.vars[name.lower()] = s
        for d, private in self.module.vars:
            self.vars[d.name.lower()] = it.make_slot(d, self)
        for e in self.module.enums:
            n = -1
            for mname, expr in e.members:
                n = to_int(it.const_eval(expr, self)) if expr is not None else n + 1
                s = Slot(n)
                s.const = True
                self.vars[mname.lower()] = s

    # Objects of class modules (and module-qualified names, Module1.Foo) dispatch to procedures.
    def vba_get(self, name: str, args: list, kwargs: dict):
        return self.interp.call_member(self, name, args, kwargs)

    def vba_let(self, name: str, args: list, kwargs: dict, value, is_set: bool = False):
        self.interp.let_member(self, name, args, kwargs, value, is_set)

    def default_name(self) -> str | None:
        for key, val in self.module.attributes.items():
            if key.lower().endswith(".vb_usermemid") and str(val).strip() == "0":
                return key.split(".")[0]
        return None

    def vba_default_get(self, args: list, kwargs: dict):
        if self.target is not None and not args:
            return self.target.vba_default_get(args, kwargs)
        name = self.default_name()
        if name is None:
            raise VBARuntimeError(438, f"{self.module.name} has no default property")
        return self.vba_get(name, args, kwargs)

    def vba_default_let(self, args: list, kwargs: dict, value):
        name = self.default_name()
        if name is None:
            raise VBARuntimeError(438, f"{self.module.name} has no default property")
        self.vba_let(name, args, kwargs, value)

    def vba_iter(self):
        for key, val in self.module.attributes.items():
            if key.lower().endswith(".vb_usermemid") and str(val).strip() == "-4":
                coll = self.vba_get(key.split(".")[0], [], {})
                if isinstance(coll, VObject):
                    return coll.vba_iter()
        if self.target is not None:
            return self.target.vba_iter()
        raise VBARuntimeError(438)


# ---------------------------------------------------------------------- frames


class Frame:
    __slots__ = ("proc", "inst", "locals", "withs", "on_error", "handler_label", "in_handler", "retname")

    def __init__(self, proc, inst):
        self.proc = proc
        self.inst = inst
        self.locals: dict = {}
        self.withs: list = []
        self.on_error = None  # None (raise), "next" or "goto"
        self.handler_label = None
        self.in_handler = False
        self.retname = None


_NO_ARGS: list = []


class Interpreter:
    def __init__(self, modules: list[P.Module], project_name: str = "VBAProject"):
        self.name = project_name
        self.modules = {m.name.lower(): m for m in modules}
        self.instances: dict[str, ModuleInstance] = {}
        self.types: dict[str, P.TypeDef] = {}
        self.globals: dict = {}  # public names of standard modules
        self.err = ErrObject()
        self.libs: list = []  # library objects whose members are global names, searched in order
        self.lib_by_name: dict = {}  # VBA, Excel, Application...
        self.constants: dict = {}
        self.host = None
        self.depth = 0
        self.steps = 0
        self.cancel = None  # callable -> True to stop
        self.deadline = None
        self.debug_lines: list[str] = []
        self.bound = False
        self.label_cache: dict = {}
        self.local_cache: dict = {}
        self.frames: list[Frame] = []  # procedures being run, innermost last

    # ---------------------------------------------------------------- setup
    def bind(self):
        """Create module instances and the table of public names (on first use)."""
        if self.bound:
            return
        self.bound = True
        for m in self.modules.values():
            self.types.update(m.types)
        for low, m in self.modules.items():
            if m.kind == "class" or m.kind == "form":
                continue
            inst = ModuleInstance(self, m)
            self.instances[low] = inst
        for low, inst in self.instances.items():
            inst.init_vars()
        for low, m in self.modules.items():
            inst = self.instances.get(low)
            if m.kind == "standard":
                g = self.globals
                for name, procs in m.procs.items():
                    if any(not p.private for p in procs):
                        g.setdefault(name, ProcRef(procs, inst))
                for d, private in m.vars:
                    if not private:
                        g.setdefault(d.name.lower(), inst.vars[d.name.lower()])
                for name, typ, expr, private in m.consts:
                    if not private:
                        g.setdefault(name.lower(), inst.vars[name.lower()])
                for e in m.enums:
                    for mname, _ in e.members:
                        g.setdefault(mname.lower(), inst.vars[mname.lower()])
            for e in m.enums:  # enum members are public in any module kind
                for mname, _ in e.members:
                    if inst is not None:
                        self.globals.setdefault(mname.lower(), inst.vars[mname.lower()])

    def add_library(self, name: str | None, obj, global_members: bool = True):
        if name:
            self.lib_by_name[name.lower()] = obj
        if global_members:
            self.libs.append(obj)

    # ---------------------------------------------------------------- public API
    def find_proc(self, name: str):
        """'Foo' or 'Module1.Foo' -> (Proc, instance) or (None, None)."""
        self.bind()
        low = name.lower()
        if "." in low:
            mod, _, pname = low.rpartition(".")
            inst = self.instances.get(mod)
            if inst is None:
                return None, None
            p = inst.module.proc(pname)
            return (p, inst) if p is not None else (None, None)
        r = self.globals.get(low)
        if isinstance(r, ProcRef):
            return r.find(None), r.inst
        for inst in self.instances.values():
            p = inst.module.proc(low)
            if p is not None:
                return p, inst
        return None, None

    def run(self, proc, inst, args: list | None = None):
        """Call a procedure from outside VBA (a macro, a UDF). Returns its result."""
        self.bind()
        self.steps = 0
        try:
            return self.call_proc(proc, inst, [(False, a) for a in (args or [])], {})
        except ExitSignal:
            return EMPTY

    # ---------------------------------------------------------------- variables
    def make_slot(self, d: P.VarDecl, inst) -> Slot:
        typ = d.type
        strlen = None
        if d.strlen is not None:
            strlen = to_int(self.const_eval(d.strlen, inst))
        if d.dims is not None:
            return Slot(self.new_array(d, inst), None)
        if typ in self.types:
            s = Slot(self.new_record(typ), None)
            return s
        if typ in SCALAR_TYPES:
            v = default_for(typ)
            if strlen is not None:
                v = " " * strlen
            return Slot(v, typ, strlen)
        if typ is None or typ in ("variant", "any"):
            return Slot(EMPTY)
        s = Slot(NOTHING)
        if d.new:
            s.new_cls = typ
        return s

    def elem_factory(self, typ):
        if typ in self.types:
            return lambda: self.new_record(typ)
        if typ is not None and typ not in SCALAR_TYPES and typ not in ("variant", "any"):
            return lambda: NOTHING
        return None

    def new_array(self, d: P.VarDecl, inst) -> VBAArray:
        etype = d.type if d.type in SCALAR_TYPES else None
        factory = self.elem_factory(d.type)
        if not d.dims:
            return VBAArray(None, etype, False, factory)
        base = inst.module.option_base if inst is not None else 0
        bounds = []
        for lo, hi in d.dims:
            lo_v = base if lo is None else to_int(self.const_eval(lo, inst))
            bounds.append((lo_v, to_int(self.const_eval(hi, inst))))
        return VBAArray(bounds, etype, True, factory)

    def new_record(self, typename: str) -> VRecord:
        td = self.types[typename]
        fields = {}
        for f in td.fields:
            fields[f.name.lower()] = self.make_slot(f, None).value
        r = VRecord(td.name, fields)
        return r

    def set_field(self, rec: VRecord, name: str, v):
        td = self.types.get(rec.typename.lower())
        if name not in rec.fields:
            raise VBARuntimeError(438, f"{rec.typename} has no member {name}")
        if td is not None:
            for f in td.fields:
                if f.name.lower() == name and f.type in SCALAR_TYPES and f.dims is None:
                    v = coerce(v, f.type)
                    break
        rec.fields[name] = copy_value(v)

    def const_eval(self, expr, inst):
        f = Frame(None, inst)
        return self.eval(expr, f)

    # ---------------------------------------------------------------- name resolution
    def resolve(self, low: str, f: Frame, create: bool = True):
        s = f.locals.get(low)
        if s is not None:
            return s
        inst = f.inst
        if inst is not None:
            s = inst.vars.get(low)
            if s is not None:
                return s
            procs = inst.module.procs.get(low)
            if procs:
                return ProcRef(procs, inst)
            if low == "me":
                return Builtin(None, "me")
            t = inst.target
            if t is not None and getattr(t, "g_" + low, None) is not None:
                return Builtin(t, low)
        g = self.globals.get(low)
        if g is not None:
            return g
        inst2 = self.instances.get(low)
        if inst2 is not None and (inst2.target is not None or inst2.module.kind != "document"):
            return Builtin(None, "module:" + low)
        if low in self.lib_by_name:
            return Builtin(None, "lib:" + low)
        if low in self.constants:
            return Builtin(None, "const:" + low)
        for lib in self.libs:
            if getattr(lib, "g_" + low, None) is not None:
                return Builtin(lib, low)
        # a document module's object can also be named by its code name (Sheet1.Range...)
        if not create:
            return None
        if f.inst is not None and f.inst.module.option_explicit:
            raise VBARuntimeError(35, f"Variable not defined: {low}")
        s = Slot(EMPTY)
        f.locals[low] = s
        return s

    def builtin_value(self, b: Builtin, f: Frame, args: list, kwargs: dict):
        name = b.name
        if b.obj is not None:
            return b.obj.vba_get(name, args, kwargs)
        if name == "me":
            v = f.inst
            if v is None:
                raise VBARuntimeError(424)
            if v.target is not None and v.module.kind == "document":
                return v
            return index_value(v, args, kwargs) if args else v
        if name.startswith("module:"):
            inst = self.instances[name[7:]]
            if inst.target is not None:
                return index_value(inst, args, kwargs) if args else inst
            return inst
        if name.startswith("lib:"):
            return self.lib_by_name[name[4:]]
        if name.startswith("const:"):
            return self.constants[name[6:]]
        raise VBARuntimeError(35)

    # ---------------------------------------------------------------- expressions
    def eval(self, n, f: Frame):
        t = type(n)
        if t is P.Lit:
            return n.value
        if t is P.Ident:
            return self.eval_ident(n, f)
        if t is P.BinOp:
            return self.eval_binop(n, f)
        if t is P.Index:
            return self.eval_index(n, f)
        if t is P.Member:
            obj = self.eval_obj(n.obj, f)
            return self.call_member(obj, n.name, _NO_ARGS, {}, f, ())
        if t is P.UnOp:
            op = n.op
            if op == "paren":
                return self.eval(n.arg, f)
            v = self.scalar(self.eval(n.arg, f))
            return op_neg(v) if op == "-" else op_not(v)
        if t is P.DateLit:
            d = parse_date(n.text)
            if d is None:
                raise VBARuntimeError(13)
            return d
        if t is P.New:
            return self.instantiate(n.cls)
        if t is P.TypeOfIs:
            v = self.eval(n.expr, f)
            return self.is_type(v, n.type)
        if t is P.Bang:
            obj = self.eval_obj(n.obj, f)
            return self.index(obj, [n.name], {})
        if t is P.EvalBracket:
            ev = self.lib_by_name.get("application")
            if ev is None:
                raise VBAUnsupported("[...] evaluation")
            return ev.vba_get("evaluate", [n.text], {})
        if t is P.AddressOf:
            raise VBAUnsupported("AddressOf")
        raise VBAUnsupported(type(n).__name__)

    def eval_ident(self, n, f: Frame):
        r = self.resolve(n.low, f)
        tr = type(r)
        if tr is Slot:
            v = r.value
            if v is NOTHING and r.new_cls is not None:
                v = r.value = self.instantiate(r.new_cls)
            return v
        if tr is ProcRef:
            p = r.find("get")
            if p is None:
                raise VBARuntimeError(450)
            return self.call_proc(p, r.inst, [], {})
        if tr is Builtin:
            return self.builtin_value(r, f, _NO_ARGS, {})
        return r.get()

    def eval_obj(self, n, f: Frame):
        """The object of obj.Member (or the With object)."""
        if n is None:
            if not f.withs:
                raise VBARuntimeError(91)
            return f.withs[-1]
        v = self.eval(n, f)
        if v is NOTHING or v is EMPTY:
            raise VBARuntimeError(91)
        return v

    def scalar(self, v):
        """The value of an object used where a value is expected (its default member)."""
        n = 0
        while isinstance(v, VObject):
            v = v.vba_default_get([], {})
            n += 1
            if n > 10:
                raise VBARuntimeError(438)
        if v is NOTHING:
            raise VBARuntimeError(91)
        return v

    def eval_args(self, args: list, f: Frame):
        """Evaluate call arguments by value -> (positional with MISSING gaps, named)."""
        pos, kw = [], {}
        for a in args:
            if a.expr is None:
                pos.append(MISSING)
                continue
            v = self.eval(a.expr, f)
            if a.name is not None:
                kw[a.name] = v
            else:
                pos.append(v)
        return pos, kw

    def ref_args(self, args: list, f: Frame):
        """Evaluate arguments for a VBA procedure: (is_ref, ref or value) so ByRef parameters
        can write back to the caller's variables."""
        pos, kw = [], {}
        for a in args:
            if a.expr is None:
                pos.append((False, MISSING))
                continue
            item = self.ref_or_value(a.expr, f)
            if a.name is not None:
                kw[a.name] = item
            else:
                pos.append(item)
        return pos, kw

    def ref_or_value(self, e, f: Frame):
        t = type(e)
        if t is P.Ident:
            r = self.resolve(e.low, f)
            if type(r) is Slot and not r.const:
                if r.value is NOTHING and r.new_cls is not None:
                    r.value = self.instantiate(r.new_cls)
                return True, r
            return False, self.eval(e, f)
        if t is P.Index and type(e.target) is P.Ident:
            r = self.resolve(e.target.low, f)
            if type(r) is Slot and isinstance(r.value, VBAArray):
                idx = [to_int(self.scalar(self.eval(a.expr, f))) for a in e.args]
                return True, ElemRef(r.value, idx)
        if t is P.Member:
            obj = self.eval_obj(e.obj, f)
            if isinstance(obj, VRecord):
                return True, FieldRef(obj, e.low, self)
        return False, self.eval(e, f)

    def eval_index(self, n, f: Frame):
        tgt = n.target
        tt = type(tgt)
        if tt is P.Ident:
            r = self.resolve(tgt.low, f, create=False)
            if r is None:
                raise self.unknown(tgt.name)
            tr = type(r)
            if tr is Slot:
                v = r.value
                if f.retname == tgt.low and not isinstance(v, (VBAArray, VObject)):
                    # Foo(x) inside Function Foo is a recursive call
                    procs = f.inst.module.procs.get(tgt.low) if f.inst is not None else None
                    if procs:
                        return self.call_user(ProcRef(procs, f.inst), n.args, f)
                if v is NOTHING and r.new_cls is not None:
                    v = r.value = self.instantiate(r.new_cls)
                if isinstance(v, VBAArray):
                    return v.get([to_int(self.scalar(self.eval(a.expr, f))) for a in n.args])
                pos, kw = self.eval_args(n.args, f)
                return self.index(v, pos, kw)
            if tr is ProcRef:
                return self.call_user(r, n.args, f)
            if tr is Builtin:
                pos, kw = self.eval_args(n.args, f)
                return self.builtin_value(r, f, pos, kw)
            pos, kw = self.eval_args(n.args, f)
            return self.index(r.get(), pos, kw)
        if tt is P.Member:
            obj = self.eval_obj(tgt.obj, f)
            return self.call_member(obj, tgt.name, n.args, None, f, ())
        v = self.eval(tgt, f)
        pos, kw = self.eval_args(n.args, f)
        return self.index(v, pos, kw)

    def unknown(self, name: str):
        """A call to a name defined nowhere: as the code ran in Excel, it is most likely a VBA or
        Excel function tse doesn't have."""
        return VBAUnsupported(f"The {name} function")

    def index(self, v, pos: list, kw: dict):
        if isinstance(v, VBAArray):
            return v.get([to_int(self.scalar(a)) for a in pos])
        return index_value(v, pos, kw)

    def call_user(self, r: ProcRef, args: list, f: Frame):
        p = r.find("get")
        if p is None:
            raise VBARuntimeError(450)
        pos, kw = self.ref_args(args, f)
        return self.call_proc(p, r.inst, pos, kw)

    def call_member(self, obj, name: str, args, kwargs, f: Frame | None = None, _=()):
        """obj.name(args). args are AST Args when f is given, else evaluated values."""
        if isinstance(obj, ModuleInstance):
            low = name.lower()
            procs = obj.module.procs.get(low)
            if procs:
                p = next((p for p in procs if p.kind in ("function", "sub", "get")), None)
                if p is None:
                    raise VBARuntimeError(450)
                if p.private and f is not None and f.inst is not obj:
                    raise VBARuntimeError(438)
                if f is not None:
                    pos, kw = self.ref_args(args, f)
                else:
                    pos, kw = [(False, a) for a in args], {k: (False, v) for k, v in (kwargs or {}).items()}
                return self.call_proc(p, obj, pos, kw)
            s = obj.vars.get(low)
            if s is not None:
                if f is not None:
                    pos, kw = self.eval_args(args, f)
                else:
                    pos, kw = args, kwargs or {}
                return self.index(s.value, pos, kw) if pos or kw else s.value
            if obj.target is not None:
                if f is not None:
                    pos, kw = self.eval_args(args, f)
                else:
                    pos, kw = args, kwargs or {}
                return obj.target.vba_get(name, pos, kw)
            raise VBARuntimeError(438, f"{obj.module.name} has no member {name}")
        if isinstance(obj, VRecord):
            low = name.lower()
            if low not in obj.fields:
                raise VBARuntimeError(438, f"{obj.typename} has no member {name}")
            v = obj.fields[low]
            if args:
                pos, kw = self.eval_args(args, f) if f is not None else (args, kwargs or {})
                return self.index(v, pos, kw)
            return v
        if isinstance(obj, VObject):
            if f is not None:
                pos, kw = self.eval_args(args, f)
            else:
                pos, kw = args, kwargs or {}
            return obj.vba_get(name, pos, kw)
        if obj is NOTHING or obj is EMPTY:
            raise VBARuntimeError(91)
        raise VBARuntimeError(424)

    def let_member(self, obj, name: str, args: list, kwargs: dict, value, is_set: bool):
        """obj.name(args) = value, args already evaluated."""
        low = name.lower()
        if isinstance(obj, ModuleInstance):
            procs = obj.module.procs.get(low)
            if procs:
                want = "set" if is_set else "let"
                p = next((p for p in procs if p.kind == want), None)
                if p is None:
                    p = next((p for p in procs if p.kind in ("let", "set")), None)
                if p is None:
                    raise VBARuntimeError(450, f"Can't assign to {name}")
                pos = [(False, a) for a in args] + [(False, value)]
                self.call_proc(p, obj, pos, {k: (False, v) for k, v in kwargs.items()})
                return
            s = obj.vars.get(low)
            if s is not None:
                if args:
                    tgt = s.value
                    if isinstance(tgt, VBAArray):
                        tgt.set([to_int(self.scalar(a)) for a in args], value)
                        return
                    raise VBARuntimeError(13)
                s.set(value)
                return
            if obj.target is not None:
                obj.target.vba_let(name, args, kwargs, value, is_set)
                return
            raise VBARuntimeError(438, f"{obj.module.name} has no member {name}")
        if isinstance(obj, VRecord):
            if args:
                tgt = obj.fields.get(low)
                if isinstance(tgt, VBAArray):
                    tgt.set([to_int(self.scalar(a)) for a in args], value)
                    return
                raise VBARuntimeError(13)
            self.set_field(obj, low, value)
            return
        if isinstance(obj, VObject):
            obj.vba_let(name, args, kwargs, value, is_set)
            return
        if obj is NOTHING or obj is EMPTY:
            raise VBARuntimeError(91)
        raise VBARuntimeError(424)

    def eval_binop(self, n, f: Frame):
        op = n.op
        if op == "is":
            a, b = self.eval(n.left, f), self.eval(n.right, f)
            return a is b or (a is NOTHING and b is NOTHING)
        a = self.scalar(self.eval(n.left, f))
        b = self.scalar(self.eval(n.right, f))
        if op == "+":
            return op_add(a, b)
        if op == "-":
            return op_sub(a, b)
        if op == "*":
            return op_mul(a, b)
        if op == "/":
            return op_div(a, b)
        if op == "&":
            return op_concat(a, b)
        if op in ("=", "<>", "<", ">", "<=", ">="):
            c = compare(a, b, self.text_compare(f))
            if c is None:
                return NULL
            if op == "=":
                return c == 0
            if op == "<>":
                return c != 0
            if op == "<":
                return c < 0
            if op == ">":
                return c > 0
            if op == "<=":
                return c <= 0
            return c >= 0
        if op in ("and", "or", "xor", "eqv", "imp"):
            return op_logic(op, a, b)
        if op == "\\":
            return op_idiv(a, b)
        if op == "mod":
            return op_mod(a, b)
        if op == "^":
            return op_pow(a, b)
        if op == "like":
            if a is NULL or b is NULL:
                return NULL
            return like(to_str(a), to_str(b), self.text_compare(f))
        raise VBAUnsupported(f"operator {op}")

    @staticmethod
    def text_compare(f: Frame) -> bool:
        return f.inst is not None and f.inst.module.option_compare_text

    def is_type(self, v, typ: str) -> bool:
        typ = typ.split(".")[-1]
        if isinstance(v, ModuleInstance):
            return v.module.name.lower() == typ or typ == "object"
        name = type_name(v).lower()
        return name == typ or (typ == "object" and isinstance(v, VObject))

    def instantiate(self, cls: str):
        low = cls.lower()
        short = low.split(".")[-1]
        m = self.modules.get(short)
        if m is not None and m.kind == "class":
            self.bind()
            inst = ModuleInstance(self, m)
            inst.init_vars()
            init = m.proc("class_initialize")
            if init is not None:
                self.call_proc(init, inst, [], {})
            return inst
        if short == "collection":
            return Collection()
        if short == "dictionary":
            return Dictionary()
        maker = getattr(self.lib_by_name.get("vba"), "create_object", None)
        if maker is not None:
            return maker(cls)
        raise VBARuntimeError(429)

    # ---------------------------------------------------------------- procedures
    def call_proc(self, proc, inst, pos: list, kw: dict):
        """Run a procedure. pos/kw hold (is_ref, ref-or-value) pairs."""
        if proc.error:
            raise VBAUnsupported(f"{proc.name} (tse can't read it: {proc.error})")
        if self.depth >= MAX_DEPTH:
            raise VBARuntimeError(28)
        f = Frame(proc, inst)
        loc = f.locals
        params = proc.params
        n = len(params)
        if len(pos) > n and not (params and params[-1].paramarray):
            raise VBARuntimeError(450)
        given: dict = {}
        for i, item in enumerate(pos):
            if i < n and params[i].paramarray:
                given[i] = ("pa", [it[1].get() if it[0] else it[1] for it in pos[i:]])
                break
            if i >= n:
                break
            given[i] = item
        if kw:
            names = {p.name.lower(): i for i, p in enumerate(params)}
            for k, item in kw.items():
                if k not in names:
                    raise VBARuntimeError(448, f"Named argument not found: {k}")
                given[names[k]] = item
        for i, p in enumerate(params):
            low = p.name.lower()
            item = given.get(i)
            if p.paramarray:
                vals = item[1] if item is not None and item[0] == "pa" else (
                    [] if item is None or item[1] is MISSING else [item[1].get() if item[0] else item[1]])
                loc[low] = Slot(VBAArray.from_list(vals, 0) if vals else VBAArray([(0, -1)]))
                continue
            if item is None or (not item[0] and item[1] is MISSING):
                if not p.optional:
                    raise VBARuntimeError(449, f"Argument not optional: {p.name}")
                if p.default is not None:
                    v = self.const_eval(p.default, inst)
                elif p.type in SCALAR_TYPES:
                    v = default_for(p.type)
                elif p.type is None or p.type == "variant":
                    v = MISSING
                else:
                    v = NOTHING
                s = Slot(EMPTY, p.type)
                s.value = coerce(v, p.type) if v is not MISSING and p.type in SCALAR_TYPES else v
                loc[low] = s
                continue
            is_ref, val = item
            if is_ref and not p.byval:
                loc[low] = val  # the caller's variable itself
                continue
            v = val.get() if is_ref else val
            if p.type in SCALAR_TYPES or p.type is None or p.type == "variant":
                if p.type in SCALAR_TYPES and isinstance(v, VObject):
                    v = self.scalar(v)
                s = Slot(EMPTY, p.type)
                s.set(copy_value(v))
            else:
                s = Slot(v)
            loc[low] = s
        if proc.kind in ("function", "get"):
            rt = proc.rtype
            if rt in self.types:
                rs = Slot(self.new_record(rt))
            elif rt in SCALAR_TYPES:
                rs = Slot(default_for(rt), rt)
            elif rt is None or rt == "variant":
                rs = Slot(EMPTY)
            else:
                rs = Slot(NOTHING)
            f.retname = proc.name.lower()
            loc[f.retname] = rs
        self.depth += 1
        self.frames.append(f)
        try:
            self.declare_locals(proc, f)
            self.exec_block(proc.body, f)
        except ExitSignal as e:
            if e.kind in ("for", "do"):
                raise VBARuntimeError(17, f"Exit {e.kind.capitalize()} not within a loop") from None
        finally:
            self.depth -= 1
            self.frames.pop()
        if f.retname is not None:
            return loc[f.retname].value
        return EMPTY

    def declare_locals(self, proc, f: Frame):
        decls = self.local_cache.get(id(proc))
        if decls is None:
            decls = []
            _collect_decls(proc.body, decls)
            self.local_cache[id(proc)] = decls
        loc = f.locals
        inst = f.inst
        statics = None
        for kind, item in decls:
            if kind == "const":
                name, typ, expr = item
                s = Slot(EMPTY)
                s.value = coerce(self.eval(expr, f), typ)
                s.const = True
                loc[name.lower()] = s
                continue
            d, static = item
            low = d.name.lower()
            if low in loc:
                continue
            if static or proc.static:
                if statics is None:
                    holder = inst.statics if inst is not None else {}
                    statics = holder.setdefault(id(proc), {})
                s = statics.get(low)
                if s is None:
                    s = statics[low] = self.make_slot(d, inst)
                loc[low] = s
            else:
                loc[low] = self.make_slot(d, inst)

    # ---------------------------------------------------------------- statements
    def labels(self, stmts: list) -> dict:
        m = self.label_cache.get(id(stmts))
        if m is None:
            m = {s.name: i for i, s in enumerate(stmts) if type(s) is P.Label}
            self.label_cache[id(stmts)] = m
        return m

    def exec_block(self, stmts: list, f: Frame, start: int = 0):
        i, n = start, len(stmts)
        execute = self.exec_stmt
        self.steps += 1  # counts empty loop bodies too, so they can be stopped
        if self.steps & 1023 == 0:
            self.tick_check()
        while i < n:
            s = stmts[i]
            self.steps += 1
            if self.steps & 1023 == 0:
                self.tick_check()
            try:
                execute(s, f)
                i += 1
            except GotoSignal as g:
                j = self.labels(stmts).get(g.label)
                if j is None:
                    raise
                i = j
            except VBARuntimeError as e:
                if e.where is None and f.proc is not None:
                    e.where = (f.proc.module.name, f.proc.name, s.line)
                if f.on_error is None or f.in_handler:
                    raise
                self.err.set_from(e, self.name)
                self.err.line = s.line
                if f.on_error == "next":
                    i += 1
                    continue
                # On Error GoTo label: run the handler here so Resume can come back
                f.in_handler = True
                try:
                    self.run_handler(f)
                except ResumeSignal as r:
                    f.in_handler = False
                    if r.mode == "next":
                        i += 1
                    elif r.mode == "label":
                        raise GotoSignal(r.label) from None
                    self.err.g_clear()
                    continue
                raise ExitSignal("proc")
            except RecursionError:
                raise VBARuntimeError(28) from None
            except (ExitSignal, ResumeSignal, VBAEnd, VBACancelled):
                raise
            except (ZeroDivisionError, OverflowError) as e:
                err = VBARuntimeError(11 if isinstance(e, ZeroDivisionError) else 6)
                err.where = (f.proc.module.name, f.proc.name, s.line) if f.proc is not None else None
                raise err from None

    def tick_check(self):
        if self.cancel is not None and self.cancel():
            raise VBACancelled()
        if self.deadline is not None and time.monotonic() > self.deadline:
            raise VBACancelled()

    def run_handler(self, f: Frame):
        loc = _find_label(f.proc.body, f.handler_label)
        if loc is None:
            raise VBARuntimeError(35, f"Label not defined: {f.handler_label}")
        stmts, idx = loc
        self.exec_block(stmts, f, idx)

    def exec_stmt(self, s, f: Frame):
        t = type(s)
        if t is P.Assign:
            return self.exec_assign(s, f)
        if t is P.CallStmt:
            return self.exec_call(s.expr, f)
        if t is P.If:
            for cond, body in s.branches:
                if to_bool(self.cond_value(cond, f)):
                    self.exec_block(body, f)
                    return
            if s.else_body:
                self.exec_block(s.else_body, f)
            return
        if t is P.For:
            return self.exec_for(s, f)
        if t is P.ForEach:
            return self.exec_foreach(s, f)
        if t is P.Do:
            return self.exec_do(s, f)
        if t is P.While:
            while to_bool(self.cond_value(s.cond, f)):
                self.exec_block(s.body, f)
            return
        if t is P.Select:
            return self.exec_select(s, f)
        if t is P.With:
            obj = self.eval(s.expr, f)
            if obj is NOTHING:
                raise VBARuntimeError(91)
            f.withs.append(obj)
            try:
                self.exec_block(s.body, f)
            finally:
                f.withs.pop()
            return
        if t is P.Dim or t is P.Const or t is P.Label or t is P.NoOp:
            return
        if t is P.Exit:
            raise ExitSignal(s.kind)
        if t is P.GoTo:
            raise GotoSignal(s.label)
        if t is P.OnError:
            if s.mode == "goto":
                f.on_error, f.handler_label = "goto", s.label
            elif s.mode == "next":
                f.on_error = "next"
            elif s.mode == "zero":
                f.on_error = None
            else:  # On Error GoTo -1: leave the handler without resuming
                f.in_handler = False
            self.err.g_clear()
            return
        if t is P.Resume:
            if not f.in_handler:
                raise VBARuntimeError(20)
            raise ResumeSignal(s.mode, s.label)
        if t is P.ReDim:
            return self.exec_redim(s, f)
        if t is P.Erase:
            for target in s.targets:
                r = self.resolve(target.low, f) if type(target) is P.Ident else None
                if type(r) is Slot and isinstance(r.value, VBAArray):
                    a = r.value
                    if a.fixed:
                        a._alloc(a.bounds)
                    else:
                        a.bounds, a.data = None, []
                else:
                    raise VBARuntimeError(13)
            return
        if t is P.DebugPrint:
            return self.exec_print(s, f)
        if t is P.EndStmt:
            raise VBAEnd()
        if t is P.Unsupported:
            raise VBAUnsupported(s.what)
        raise VBAUnsupported(t.__name__)

    def cond_value(self, cond, f):
        v = self.scalar(self.eval(cond, f))
        if v is NULL:
            return False
        return v

    def exec_call(self, e, f: Frame):
        t = type(e)
        if t is P.Ident:
            r = self.resolve(e.low, f, create=False)
            if r is None:
                raise self.unknown(e.name)
            tr = type(r)
            if tr is ProcRef:
                p = r.find(None)
                self.call_proc(p, r.inst, [], {})
                return
            if tr is Builtin:
                self.builtin_value(r, f, _NO_ARGS, {})
                return
            if tr is Slot and isinstance(r.value, VObject):
                return  # a bare object reference as a statement: nothing to do
            raise VBARuntimeError(35, f"Sub or Function not defined: {e.name}")
        if t is P.Index or t is P.Member:
            if t is P.Index and type(e.target) is P.Ident:
                r = self.resolve(e.target.low, f, create=False)
                if r is None:
                    raise self.unknown(e.target.name)
                if type(r) is ProcRef:
                    p = r.find(None)
                    pos, kw = self.ref_args(e.args, f)
                    self.call_proc(p, r.inst, pos, kw)
                    return
            self.eval(e, f)
            return
        self.eval(e, f)

    def let_value(self, v):
        if isinstance(v, VObject):
            return self.scalar(v)
        if v is NOTHING:
            raise VBARuntimeError(91)
        return copy_value(v)

    def exec_assign(self, s, f: Frame):
        tgt = s.target
        value = self.eval(s.expr, f)
        if s.set:
            if not (isinstance(value, VObject) or value is NOTHING):
                raise VBARuntimeError(424)
        tt = type(tgt)
        if tt is P.Ident:
            r = self.resolve(tgt.low, f)
            tr = type(r)
            if tr is ProcRef:
                want = "set" if s.set else "let"
                p = r.find(want) or r.find("let") or r.find("set")
                if p is None or p.kind not in ("let", "set"):
                    raise VBARuntimeError(450, f"Can't assign to {tgt.name}")
                self.call_proc(p, r.inst, [(False, value)], {})
                return
            if tr is Builtin:
                obj = self.builtin_value(r, f, _NO_ARGS, {})
                if isinstance(obj, VObject) and not s.set:
                    obj.vba_default_let([], {}, self.let_value(value))
                    return
                raise VBARuntimeError(450, f"Can't assign to {tgt.name}")
            if not s.set:
                if isinstance(r.value, VObject) and not isinstance(value, VObject):
                    # obj = 5 assigns the object's default property
                    r.value.vba_default_let([], {}, value)
                    return
                value = self.let_value(value)
            r.set(value)
            return
        if not s.set and isinstance(value, VObject):
            value = self.scalar(value)
        elif not s.set:
            value = copy_value(value)
        if tt is P.Index:
            inner = tgt.target
            if type(inner) is P.Ident:
                r = self.resolve(inner.low, f)
                tr = type(r)
                if tr is Slot:
                    v = r.value
                    if isinstance(v, VBAArray):
                        v.set([to_int(self.scalar(self.eval(a.expr, f))) for a in tgt.args], value)
                        return
                    pos, kw = self.eval_args(tgt.args, f)
                    if isinstance(v, VObject):
                        v.vba_default_let(pos, kw, value)
                        return
                    raise VBARuntimeError(13 if v is not NOTHING else 91)
                if tr is ProcRef:
                    p = r.find("set" if s.set else "let") or r.find("let")
                    if p is None or p.kind not in ("let", "set"):
                        raise VBARuntimeError(450, f"Can't assign to {inner.name}")
                    pos, kw = self.ref_args(tgt.args, f)
                    self.call_proc(p, r.inst, pos + [(False, value)], kw)
                    return
                if tr is Builtin:
                    if r.obj is not None and r.name == "mid" and getattr(r.obj, "vba_lib", False):
                        return self.mid_statement(tgt, value, f)
                    pos, kw = self.eval_args(tgt.args, f)
                    if r.obj is not None:
                        r.obj.vba_let(r.name, pos, kw, value, s.set)
                        return
                    obj = self.builtin_value(r, f, pos, kw)
                    if isinstance(obj, VObject):
                        obj.vba_default_let([], {}, value)
                        return
                    raise VBARuntimeError(450)
            if type(inner) is P.Member:
                obj = self.eval_obj(inner.obj, f)
                pos, kw = self.eval_args(tgt.args, f)
                self.let_member(obj, inner.name, pos, kw, value, s.set)
                return
            obj = self.eval(inner, f)
            pos, kw = self.eval_args(tgt.args, f)
            if isinstance(obj, VBAArray):
                obj.set([to_int(self.scalar(a)) for a in pos], value)
                return
            if isinstance(obj, VObject):
                obj.vba_default_let(pos, kw, value)
                return
            raise VBARuntimeError(424)
        if tt is P.Member:
            obj = self.eval_obj(tgt.obj, f)
            self.let_member(obj, tgt.name, [], {}, value, s.set)
            return
        if tt is P.Bang:
            obj = self.eval_obj(tgt.obj, f)
            obj.vba_default_let([tgt.name], {}, value)
            return
        raise VBARuntimeError(424)

    def mid_statement(self, tgt, value, f: Frame):
        args = tgt.args
        if len(args) < 2:
            raise VBARuntimeError(5)
        ok, ref = self.ref_or_value(args[0].expr, f)
        if not ok:
            raise VBARuntimeError(5)
        s = to_str(ref.get())
        start = to_int(self.scalar(self.eval(args[1].expr, f)))
        new = to_str(value)
        length = len(new)
        if len(args) > 2 and args[2].expr is not None:
            length = min(length, to_int(self.scalar(self.eval(args[2].expr, f))))
        if start < 1:
            raise VBARuntimeError(5)
        i = start - 1
        length = min(length, len(s) - i)
        if length > 0:
            s = s[:i] + new[:length] + s[i + length:]
        ref.set(s)

    def target_ref(self, var, f: Frame):
        """The variable a For loop counts with."""
        if type(var) is P.Ident:
            r = self.resolve(var.low, f)
            if type(r) is Slot:
                return r
        ok, ref = self.ref_or_value(var, f)
        if ok:
            return ref
        return _AssignRef(self, var, f)

    def exec_for(self, s, f: Frame):
        ref = self.target_ref(s.var, f)
        start = self.scalar(self.eval(s.start, f))
        end = self.scalar(self.eval(s.end, f))
        step = self.scalar(self.eval(s.step, f)) if s.step is not None else 1
        from .values import to_num

        end_n, step_n = to_num(end), to_num(step)
        ref.set(start)
        body = s.body
        while True:
            v = to_num(ref.get())
            if (step_n >= 0 and v > end_n) or (step_n < 0 and v < end_n):
                return
            try:
                self.exec_block(body, f)
            except ExitSignal as e:
                if e.kind == "for":
                    return
                raise
            cur = ref.get()
            ref.set(op_add(cur, step))

    def exec_foreach(self, s, f: Frame):
        coll = self.eval(s.coll, f)
        if isinstance(coll, VBAArray):
            items = list(coll.data) if coll.bounds is not None else []
        elif isinstance(coll, VObject):
            items = coll.vba_iter()
        elif coll is NOTHING or coll is EMPTY:
            raise VBARuntimeError(91 if coll is NOTHING else 424)
        else:
            raise VBARuntimeError(13 if coll is not NULL else 94)
        ref = self.target_ref(s.var, f)
        for item in items:
            if isinstance(ref, Slot):
                if ref.type is not None:
                    ref.set(item)
                else:
                    ref.value = item
            else:
                ref.set(item)
            try:
                self.exec_block(s.body, f)
            except ExitSignal as e:
                if e.kind == "for":
                    return
                raise

    def exec_do(self, s, f: Frame):
        pre, post = s.pre, s.post
        while True:
            if pre is not None:
                c = to_bool(self.cond_value(pre[1], f))
                if (pre[0] == "while") != c:
                    return
            try:
                self.exec_block(s.body, f)
            except ExitSignal as e:
                if e.kind == "do":
                    return
                raise
            if post is not None:
                c = to_bool(self.cond_value(post[1], f))
                if (post[0] == "while") != c:
                    return

    def exec_select(self, s, f: Frame):
        v = self.scalar(self.eval(s.expr, f))
        text = self.text_compare(f)
        for items, body in s.cases:
            for item in items:
                kind = item[0]
                if kind == "val":
                    c = compare(v, self.scalar(self.eval(item[1], f)), text)
                    ok = c == 0
                elif kind == "range":
                    lo = compare(v, self.scalar(self.eval(item[1], f)), text)
                    hi = compare(v, self.scalar(self.eval(item[2], f)), text)
                    ok = lo is not None and hi is not None and lo >= 0 and hi <= 0
                else:
                    c = compare(v, self.scalar(self.eval(item[2], f)), text)
                    op = item[1]
                    ok = c is not None and {"=": c == 0, "<>": c != 0, "<": c < 0, ">": c > 0, "<=": c <= 0,
                                            ">=": c >= 0}.get(op, False)
                if ok:
                    self.exec_block(body, f)
                    return
        if s.else_body:
            self.exec_block(s.else_body, f)

    def exec_redim(self, s, f: Frame):
        for target, dims, typ in s.items:
            base = f.inst.module.option_base if f.inst is not None else 0
            bounds = []
            for lo, hi in dims:
                lo_v = base if lo is None else to_int(self.scalar(self.eval(lo, f)))
                bounds.append((lo_v, to_int(self.scalar(self.eval(hi, f)))))
            if type(target) is P.Ident:
                r = f.locals.get(target.low)
                if r is None:
                    r = self.resolve(target.low, f, create=False)
                if r is None or type(r) is not Slot:
                    r = f.locals[target.low] = Slot(EMPTY)
                arr = r.value
                if not isinstance(arr, VBAArray):
                    etype = typ if typ in SCALAR_TYPES else None
                    arr = VBAArray(None, etype, False, self.elem_factory(typ))
                    r.value = arr
                arr.redim(bounds, s.preserve)
                continue
            if type(target) is P.Member:
                obj = self.eval_obj(target.obj, f)
                cur = self.call_member(obj, target.name, [], {})
                if not isinstance(cur, VBAArray):
                    cur = VBAArray(None)
                    cur.redim(bounds, False)
                    self.let_member(obj, target.name, [], {}, cur, False)
                else:
                    cur.redim(bounds, s.preserve)
                continue
            raise VBAUnsupported("ReDim of this expression")

    def exec_print(self, s, f: Frame):
        out = []
        for item in s.items:
            if item == ";":
                continue
            if item == ",":
                out.append("\t")
                continue
            v = self.scalar(self.eval(item, f))
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                txt = to_str(v)
                out.append((txt if txt.startswith("-") else " " + txt) + " ")
            elif v is NULL:
                out.append("Null")
            else:
                out.append(to_str(v))
        text = "".join(out)
        self.debug_lines.append(text)
        del self.debug_lines[:-200]
        if self.host is not None:
            self.host.debug_print(text)


class _AssignRef:
    """A For/For Each counter that is an object property: read and written through the tree."""

    def __init__(self, interp, var, f):
        self.interp, self.var, self.f = interp, var, f

    def get(self):
        return self.interp.eval(self.var, self.f)

    def set(self, v):
        self.interp.exec_assign(P.Assign(self.var, P.Lit(v), isinstance(v, VObject)), self.f)


def _collect_decls(stmts: list, out: list):
    for s in stmts:
        t = type(s)
        if t is P.Dim:
            for d in s.decls:
                out.append(("var", (d, s.static)))
        elif t is P.Const:
            for item in s.items:
                out.append(("const", item))
        elif t is P.If:
            for _, b in s.branches:
                _collect_decls(b, out)
            if s.else_body:
                _collect_decls(s.else_body, out)
        elif t is P.Select:
            for _, b in s.cases:
                _collect_decls(b, out)
            if s.else_body:
                _collect_decls(s.else_body, out)
        elif t in (P.For, P.ForEach, P.Do, P.While, P.With):
            _collect_decls(s.body, out)


def _find_label(stmts: list, label: str):
    for i, s in enumerate(stmts):
        t = type(s)
        if t is P.Label and s.name == label:
            return stmts, i
        subs = []
        if t is P.If:
            subs = [b for _, b in s.branches] + ([s.else_body] if s.else_body else [])
        elif t is P.Select:
            subs = [b for _, b in s.cases] + ([s.else_body] if s.else_body else [])
        elif t in (P.For, P.ForEach, P.Do, P.While, P.With):
            subs = [s.body]
        for b in subs:
            r = _find_label(b, label)
            if r is not None:
                return r
    return None


__all__ = ["Interpreter", "ModuleInstance", "Slot", "VDate", "call_bound"]
