"""Objects VBA code can use: the member-dispatch protocol, Collection, Dictionary and Err."""
from __future__ import annotations

import inspect

from .errors import VBARuntimeError
from .values import EMPTY, MISSING, NOTHING, VBAArray, compare, to_int, to_str

_SIGS: dict = {}


def _params(fn):
    """(positional parameter names, required names, accepts *args) for a method."""
    key = getattr(fn, "__func__", fn)
    info = _SIGS.get(key)
    if info is None:
        names, required, var = [], set(), False
        for p in inspect.signature(fn).parameters.values():
            if p.kind == p.VAR_POSITIONAL:
                var = True
            elif p.kind in (p.POSITIONAL_OR_KEYWORD, p.KEYWORD_ONLY):
                names.append(p.name)
                if p.default is p.empty:
                    required.add(p.name)
        info = _SIGS[key] = (names, required, var)
    return info


def call_bound(fn, args: list, kwargs: dict, lead: tuple = ()):
    """Call a Python implementation with VBA arguments: positional (MISSING = left out) and named
    (lower-case names). lead: values passed before the VBA arguments (e.g. the value being set)."""
    names, required, var = _params(fn)
    names = names[len(lead):]
    if not var and len(args) > len(names):
        raise VBARuntimeError(450)
    if var:
        pos = list(args)
        if kwargs:
            raise VBARuntimeError(446, "Object doesn't support named arguments")
        return fn(*lead, *pos)
    call = {}
    for name, a in zip(names, args):
        if a is not MISSING or name in required:  # IsMissing(x) must see the Missing value
            call[name] = a
    for k, v in kwargs.items():
        if k not in names:
            raise VBARuntimeError(448, f"Named argument not found: {k}")
        call[k] = v
    for r in required:
        if r not in call and r in names:
            raise VBARuntimeError(449)
    return fn(*lead, **call)


class VObject:
    """Base for objects implemented in Python. A member Foo is read by g_foo(...) (properties and
    methods alike) and assigned by s_foo(value, ...)."""

    vba_typename = "Object"
    default_member: str | None = None

    def vba_get(self, name: str, args: list, kwargs: dict):
        m = getattr(self, "g_" + name.lower(), None)
        if m is None:
            raise VBARuntimeError(438, f"Object doesn't support this property or method ({name})")
        if args or kwargs:
            names, _, var = _params(m)
            if not names and not var:
                # Foo(1) where Foo takes no arguments: index the result (Cells(1, 2), Items()(0))
                return index_value(m(), args, kwargs)
        return call_bound(m, args, kwargs)

    def vba_let(self, name: str, args: list, kwargs: dict, value, is_set: bool = False):
        m = getattr(self, "s_" + name.lower(), None)
        if m is not None:
            call_bound(m, args, kwargs, (value,))
            return
        if getattr(self, "g_" + name.lower(), None) is None:
            raise VBARuntimeError(438, f"Object doesn't support this property or method ({name})")
        target = self.vba_get(name, args, kwargs)
        if isinstance(target, VObject):
            target.vba_default_let([], {}, value)
            return
        raise VBARuntimeError(450 if args else 438, f"Can't assign to {name}")

    def vba_default_get(self, args: list, kwargs: dict):
        if self.default_member is None:
            raise VBARuntimeError(438, f"{self.vba_typename} has no default property")
        return self.vba_get(self.default_member, args, kwargs)

    def vba_default_let(self, args: list, kwargs: dict, value):
        if self.default_member is None:
            raise VBARuntimeError(438, f"{self.vba_typename} has no default property")
        self.vba_let(self.default_member, args, kwargs, value)

    def vba_iter(self):
        raise VBARuntimeError(438, f"For Each can't loop over a {self.vba_typename}")


def index_value(v, args: list, kwargs: dict | None = None):
    """v(args): an array element or the object's default member."""
    if isinstance(v, VBAArray):
        if kwargs:
            raise VBARuntimeError(13)
        return v.get([to_int(a) for a in args])
    if isinstance(v, VObject):
        return v.vba_default_get(args, kwargs or {})
    if v is NOTHING:
        raise VBARuntimeError(91)
    if not args and not kwargs:
        return v
    raise VBARuntimeError(13)


# ---------------------------------------------------------------------- Collection


class Collection(VObject):
    vba_typename = "Collection"
    default_member = "item"

    def __init__(self):
        self.items: list = []
        self.keys: list = []  # lower-case key or None, parallel to items

    def _index(self, index) -> int:
        if isinstance(index, str):
            k = index.lower()
            for i, kk in enumerate(self.keys):
                if kk == k:
                    return i
            raise VBARuntimeError(5)
        i = to_int(index)
        if not 1 <= i <= len(self.items):
            raise VBARuntimeError(9)
        return i - 1

    def g_add(self, item, key=None, before=None, after=None):
        k = None
        if key is not None and key is not MISSING:
            k = to_str(key).lower()
            if k in self.keys:
                raise VBARuntimeError(457)
        if before is not None and before is not MISSING:
            pos = self._index(before)
        elif after is not None and after is not MISSING:
            pos = self._index(after) + 1
        else:
            pos = len(self.items)
        self.items.insert(pos, item)
        self.keys.insert(pos, k)

    def g_count(self):
        return len(self.items)

    def g_item(self, index):
        return self.items[self._index(index)]

    def g_remove(self, index):
        i = self._index(index)
        del self.items[i]
        del self.keys[i]

    def g__newenum(self):
        return self

    def vba_iter(self):
        return iter(list(self.items))


# ---------------------------------------------------------------------- Scripting.Dictionary


class _Key:
    """A dictionary key compared like Scripting.Dictionary (text mode ignores case)."""

    __slots__ = ("v", "h", "_text")

    def __init__(self, v, text: bool):
        self.v = v
        if isinstance(v, str):
            self.h = hash(("s", v.lower() if text else v))
        elif isinstance(v, VObject):
            self.h = hash(("o", id(v)))
        elif isinstance(v, (int, float, bool)):
            self.h = hash(("n", float(v)))
        else:
            self.h = hash(("x", repr(v)))
        self._text = text

    def __hash__(self):
        return self.h

    def __eq__(self, other):
        a, b = self.v, other.v
        if isinstance(a, str) and isinstance(b, str):
            return (a.lower() == b.lower()) if self._text else a == b
        if isinstance(a, VObject) or isinstance(b, VObject):
            return a is b
        if isinstance(a, str) or isinstance(b, str):
            return False
        try:
            return compare(a, b) == 0
        except VBARuntimeError:
            return False


class Dictionary(VObject):
    vba_typename = "Dictionary"
    default_member = "item"

    def __init__(self):
        self.d: dict = {}
        self.text = False

    def _k(self, key):
        if key is MISSING:
            raise VBARuntimeError(449)
        return _Key(EMPTY if key is None else key, self.text)

    def g_add(self, key, item):
        k = self._k(key)
        if k in self.d:
            raise VBARuntimeError(457)
        self.d[k] = item

    def g_exists(self, key):
        return self._k(key) in self.d

    def g_item(self, key):
        k = self._k(key)
        if k not in self.d:
            self.d[k] = EMPTY  # reading a missing key adds it, as Scripting.Dictionary does
        return self.d[k]

    def s_item(self, value, key):
        self.d[self._k(key)] = value

    def g_count(self):
        return len(self.d)

    def g_keys(self):
        return VBAArray.from_list([k.v for k in self.d], 0) if self.d else _empty_array()

    def g_items(self):
        return VBAArray.from_list(list(self.d.values()), 0) if self.d else _empty_array()

    def g_remove(self, key):
        k = self._k(key)
        if k not in self.d:
            raise VBARuntimeError(32811, "Element not found")
        del self.d[k]

    def g_removeall(self):
        self.d.clear()

    def g_comparemode(self):
        return 1 if self.text else 0

    def s_comparemode(self, value):
        if self.d:
            raise VBARuntimeError(5)
        self.text = to_int(value) == 1

    def s_key(self, value, key):
        k = self._k(key)
        if k not in self.d:
            raise VBARuntimeError(32811, "Element not found")
        nk = self._k(value)
        if nk in self.d:
            raise VBARuntimeError(457)
        self.d = {(nk if kk == k else kk): v for kk, v in self.d.items()}

    def vba_iter(self):
        return iter([k.v for k in self.d])


def _empty_array() -> VBAArray:
    a = VBAArray([(0, -1)])
    return a


# ---------------------------------------------------------------------- Err


class ErrObject(VObject):
    vba_typename = "ErrObject"
    default_member = "number"

    def __init__(self):
        self.number = 0
        self.description = ""
        self.source = ""
        self.line = 0

    def set_from(self, e: VBARuntimeError, project_name: str = "VBAProject"):
        self.number = e.number
        self.description = e.description
        self.source = e.source or project_name
        self.line = 0

    def g_number(self):
        return self.number

    def s_number(self, v):
        self.number = to_int(v)

    def g_description(self):
        return self.description

    def s_description(self, v):
        self.description = to_str(v)

    def g_source(self):
        return self.source

    def s_source(self, v):
        self.source = to_str(v)

    def g_helpfile(self):
        return ""

    def g_helpcontext(self):
        return 0

    def g_lastdllerror(self):
        return 0

    def g_clear(self):
        self.number, self.description, self.source = 0, "", ""

    def g_raise(self, number, source=None, description=None, helpfile=None, helpcontext=None):
        e = VBARuntimeError(to_int(number), None if description is None else to_str(description),
                            "" if source is None else to_str(source))
        raise e
