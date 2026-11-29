"""VBA run-time values: Variant subtypes, arrays, coercion and operators."""
from __future__ import annotations

import datetime as dt
import math
import re

from .errors import VBARuntimeError


class _Special:
    __slots__ = ("name",)

    def __init__(self, name):
        self.name = name

    def __repr__(self):
        return self.name

    def __bool__(self):
        return False


EMPTY = _Special("Empty")
NULL = _Special("Null")
NOTHING = _Special("Nothing")
MISSING = _Special("Missing")  # an Optional Variant parameter that wasn't passed


class VDate(float):
    """A VBA Date: days since 1899-12-30, the time of day as the fraction."""

    __slots__ = ()

    def __repr__(self):
        return f"#{date_to_str(self)}#"


class VErr:
    """A Variant of subtype Error (CVErr(xlErrNA) etc.)."""

    __slots__ = ("number",)

    def __init__(self, number: int):
        self.number = number

    def __eq__(self, other):
        return isinstance(other, VErr) and other.number == self.number

    def __hash__(self):
        return hash(("verr", self.number))

    def __repr__(self):
        return f"Error {self.number}"


class VRecord:
    """An instance of a user-defined Type."""

    __slots__ = ("typename", "fields")

    def __init__(self, typename: str, fields: dict):
        self.typename = typename
        self.fields = fields

    def copy(self) -> "VRecord":
        return VRecord(self.typename, {k: copy_value(v) for k, v in self.fields.items()})


INT_TYPES = {"integer": (-32768, 32767), "long": (-2 ** 31, 2 ** 31 - 1), "byte": (0, 255),
             "longlong": (-2 ** 63, 2 ** 63 - 1), "longptr": (-2 ** 63, 2 ** 63 - 1)}
FLOAT_TYPES = {"single", "double", "currency", "decimal"}


class VBAArray:
    """A VBA array: any number of dimensions with their own lower bounds, stored column-major
    (first index varies fastest), which is also the order For Each visits elements."""

    __slots__ = ("bounds", "data", "etype", "fixed", "factory", "_strides")

    def __init__(self, bounds: list | None, etype: str | None = None, fixed: bool = False, factory=None):
        self.etype = etype  # declared scalar element type (None = Variant or objects)
        self.fixed = fixed
        self.factory = factory  # makes each element's initial value (records, Nothing for objects)
        self.bounds = None
        self.data: list = []
        self._strides: list = []
        if bounds is not None:
            self._alloc(bounds)

    def _alloc(self, bounds):
        size = 1
        strides = []
        for lo, hi in bounds:
            if hi < lo - 1:
                raise VBARuntimeError(9)
            strides.append(size)
            size *= hi - lo + 1
        self.bounds = [tuple(b) for b in bounds]
        self._strides = strides
        if self.factory is not None:
            self.data = [self.factory() for _ in range(size)]
        else:
            d = default_for(self.etype)
            self.data = [d] * size

    @classmethod
    def from_list(cls, items: list, base: int = 0) -> "VBAArray":
        a = cls([(base, base + len(items) - 1)])
        a.data = list(items)
        return a

    @classmethod
    def from_rows(cls, rows: list[list], base: int = 1) -> "VBAArray":
        nr = len(rows)
        nc = max((len(r) for r in rows), default=0)
        a = cls([(base, base + nr - 1), (base, base + nc - 1)])
        data = a.data
        for i, row in enumerate(rows):
            for j, v in enumerate(row):
                data[i + j * nr] = v
        return a

    @property
    def allocated(self) -> bool:
        return self.bounds is not None

    @property
    def ndim(self) -> int:
        return len(self.bounds) if self.bounds else 0

    def _flat(self, idxs) -> int:
        b = self.bounds
        if b is None or len(idxs) != len(b):
            raise VBARuntimeError(9)
        off = 0
        for (lo, hi), st, i in zip(b, self._strides, idxs):
            if not lo <= i <= hi:
                raise VBARuntimeError(9)
            off += (i - lo) * st
        return off

    def get(self, idxs):
        return self.data[self._flat(idxs)]

    def set(self, idxs, v):
        if self.etype is not None:
            v = coerce(v, self.etype)
        self.data[self._flat(idxs)] = v

    def lbound(self, dim: int = 1) -> int:
        if self.bounds is None or not 1 <= dim <= len(self.bounds):
            raise VBARuntimeError(9)
        return self.bounds[dim - 1][0]

    def ubound(self, dim: int = 1) -> int:
        if self.bounds is None or not 1 <= dim <= len(self.bounds):
            raise VBARuntimeError(9)
        return self.bounds[dim - 1][1]

    def copy(self) -> "VBAArray":
        a = VBAArray(None, self.etype, False, self.factory)
        a.bounds = list(self.bounds) if self.bounds is not None else None
        a._strides = list(self._strides) if self.bounds is not None else []
        a.data = [copy_value(v) for v in self.data]
        return a

    def redim(self, bounds, preserve: bool):
        if self.fixed:
            raise VBARuntimeError(10)
        if not preserve or self.bounds is None:
            self._alloc(bounds)
            return
        if len(bounds) != len(self.bounds) or any(tuple(b) != o for b, o in zip(bounds[:-1], self.bounds[:-1])):
            raise VBARuntimeError(9)
        old = self.data
        per = 1
        for lo, hi in self.bounds[:-1]:
            per *= hi - lo + 1
        lo, hi = bounds[-1]
        olo = self.bounds[-1][0]
        if lo != olo:
            raise VBARuntimeError(9)
        n = per * (hi - lo + 1)
        if n <= len(old):
            data = old[:n]
        else:
            f = self.factory
            data = old + ([f() for _ in range(n - len(old))] if f else [default_for(self.etype)] * (n - len(old)))
        self._alloc(bounds)
        self.data = data

    def rows(self) -> list[list]:
        """As a list of rows (a 1-D array is one row)."""
        if self.bounds is None:
            return []
        if len(self.bounds) == 1:
            return [list(self.data)]
        if len(self.bounds) != 2:
            raise VBARuntimeError(13)
        (r1, r2), (c1, c2) = self.bounds
        nr = r2 - r1 + 1
        return [[self.data[i + j * nr] for j in range(c2 - c1 + 1)] for i in range(nr)]

    def __repr__(self):
        return f"VBAArray({self.bounds}, {self.data[:10]!r})"


def copy_value(v):
    """Assignment copies arrays and records (they are values in VBA, not references)."""
    if isinstance(v, VBAArray):
        return v.copy()
    if isinstance(v, VRecord):
        return v.copy()
    return v


def default_for(typ: str | None):
    if typ is None or typ == "variant" or typ == "any":
        return EMPTY
    if typ in INT_TYPES:
        return 0
    if typ in FLOAT_TYPES:
        return 0.0
    if typ == "string":
        return ""
    if typ == "boolean":
        return False
    if typ == "date":
        return VDate(0.0)
    return NOTHING


# ---------------------------------------------------------------------- dates

_EPOCH = dt.datetime(1899, 12, 30)


def serial_to_datetime(x: float) -> dt.datetime:
    days = math.trunc(x)
    frac = abs(x - days)
    secs = round(frac * 86400)
    return _EPOCH + dt.timedelta(days=days, seconds=secs)


def datetime_to_serial(d) -> VDate:
    if isinstance(d, dt.datetime):
        delta = d - _EPOCH
        days = delta.days
        frac = (delta.seconds + delta.microseconds / 1e6) / 86400
        # before 1899-12-30 the time still counts forward: -1.25 is 1899-12-29 06:00
        return VDate(days - frac if days < 0 else days + frac)
    if isinstance(d, dt.date):
        return VDate((dt.datetime(d.year, d.month, d.day) - _EPOCH).days)
    if isinstance(d, dt.time):
        return VDate((d.hour * 3600 + d.minute * 60 + d.second) / 86400)
    raise VBARuntimeError(13)


def date_to_str(x: float) -> str:
    d = serial_to_datetime(x)
    days = math.trunc(x)
    has_time = abs(x - days) > 1e-12
    ds = f"{d.month}/{d.day}/{d.year}"
    h = d.hour % 12 or 12
    ts = f"{h}:{d.minute:02d}:{d.second:02d} {'AM' if d.hour < 12 else 'PM'}"
    if days == 0 and has_time:
        return ts
    return f"{ds} {ts}" if has_time else ds


_MONTHS = {m: i + 1 for i, m in enumerate(
    ["january", "february", "march", "april", "may", "june", "july", "august", "september", "october",
     "november", "december"])}
_MONTHS.update({k[:3]: v for k, v in list(_MONTHS.items())})
_TIME_RE = re.compile(r"(\d{1,2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?\s*([ap]\.?m\.?)?$", re.I)
_TIME_AP_RE = re.compile(r"(\d{1,2})\s*([ap]\.?m\.?)$", re.I)


def parse_date(s: str) -> VDate | None:
    """Parse a date/time string the way CDate does (US month/day order)."""
    s = s.strip()
    if not s:
        return None
    date_part, time_part = s, ""
    m = re.search(r"\s(\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?\s*(?:[ap]\.?m\.?)?|\d{1,2}\s*[ap]\.?m\.?)$", s, re.I)
    if m:
        date_part, time_part = s[:m.start()].strip(), m.group(1)
    elif _TIME_RE.match(s) or _TIME_AP_RE.match(s):
        date_part, time_part = "", s
    days = 0
    if date_part:
        d = _parse_date_part(date_part)
        if d is None:
            return None
        days = (d - _EPOCH).days
    frac = 0.0
    if time_part:
        t = _parse_time(time_part)
        if t is None:
            return None
        frac = t
    return VDate(days + frac)


def _parse_date_part(s: str) -> dt.datetime | None:
    s = s.strip().rstrip(",")
    m = re.fullmatch(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", s)
    try:
        if m:
            return dt.datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        m = re.fullmatch(r"(\d{1,2})[-/.](\d{1,2})(?:[-/.](\d{2,4}))?", s)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            y = int(m.group(3)) if m.group(3) else dt.date.today().year
            if m.group(3) and len(m.group(3)) == 2:
                y += 2000 if y < 30 else 1900
            if a > 12 and b <= 12:
                a, b = b, a
            return dt.datetime(y, a, b)
        words = re.split(r"[\s,\-/]+", s.lower())
        words = [w for w in words if w]
        month = day = year = None
        for w in words:
            if w.isdigit():
                n = int(w)
                if day is None and n <= 31 and (len(w) <= 2):
                    day = n
                else:
                    year = n
            elif w[:3] in _MONTHS and month is None:
                month = _MONTHS[w[:3]]
            elif w in ("mon", "tue", "wed", "thu", "fri", "sat", "sun", "monday", "tuesday", "wednesday",
                       "thursday", "friday", "saturday", "sunday"):
                continue
            else:
                return None
        if month is None or day is None:
            return None
        if year is None:
            year = dt.date.today().year
        elif year < 100:
            year += 2000 if year < 30 else 1900
        return dt.datetime(year, month, day)
    except ValueError:
        return None


def _parse_time(s: str) -> float | None:
    m = _TIME_RE.match(s.strip())
    if m:
        h, mi = int(m.group(1)), int(m.group(2))
        sec = float(m.group(3)) if m.group(3) else 0.0
        ap = m.group(4)
    else:
        m = _TIME_AP_RE.match(s.strip())
        if not m:
            return None
        h, mi, sec, ap = int(m.group(1)), 0, 0.0, m.group(2)
    if ap:
        if h > 12:
            return None
        h = h % 12 + (12 if ap[0].lower() == "p" else 0)
    if h > 23 or mi > 59 or sec >= 60:
        return None
    return (h * 3600 + mi * 60 + sec) / 86400


# ---------------------------------------------------------------------- conversions

_NUM_RE = re.compile(r"^[+-]?(\d[\d,]*\.?\d*|\.\d+)([eEdD][+-]?\d+)?$")


def parse_number(s: str):
    """A numeric string -> int/float, or None (CDbl rules: thousands separators, &H, currency sign,
    a trailing or parenthesised minus)."""
    t = s.strip()
    if not t:
        return None
    neg = False
    if t.startswith("(") and t.endswith(")"):
        t, neg = t[1:-1].strip(), True
    if t.endswith("-") and len(t) > 1:
        t, neg = t[:-1].strip(), not neg
    if t[:1] in "+-" and t[1:2] == "$":
        t = t[0] + t[2:]
    elif t.startswith("$"):
        t = t[1:]
    if t[:2].lower() == "&h":
        try:
            return int(t[2:], 16)
        except ValueError:
            return None
    if t[:2].lower() == "&o":
        try:
            return int(t[2:], 8)
        except ValueError:
            return None
    if t.endswith("%"):
        t = t[:-1]
    if not _NUM_RE.match(t):
        return None
    t = t.replace(",", "").replace("d", "e").replace("D", "e")
    try:
        if "." in t or "e" in t.lower():
            v = float(t)
        else:
            v = int(t)
    except ValueError:
        return None
    return -v if neg else v


def is_numeric(v) -> bool:
    if v is EMPTY:
        return True
    t = type(v)
    if t is bool or t is int or t is float:
        return True
    if t is VDate:
        return False
    if t is str:
        return parse_number(v) is not None
    return False


def to_num(v):
    """Coerce to int or float for arithmetic (error 13 if impossible)."""
    t = type(v)
    if t is int or t is float:
        return v
    if t is bool:
        return -1 if v else 0
    if v is EMPTY:
        return 0
    if t is VDate:
        return float(v)
    if t is str:
        n = parse_number(v)
        if n is None:
            d = parse_date(v) if any(ch in v for ch in "/:") else None
            if d is not None:
                return float(d)
            raise VBARuntimeError(13)
        return n
    if v is NULL:
        raise VBARuntimeError(94)
    raise VBARuntimeError(13)


def to_float(v) -> float:
    return float(to_num(v))


def to_int(v) -> int:
    """Round to an integer the way CLng does (banker's rounding)."""
    n = to_num(v)
    if type(n) is int:
        return n
    if math.isnan(n) or math.isinf(n):
        raise VBARuntimeError(6)
    return int(round(n))


def num_to_str(x) -> str:
    if type(x) is int:
        return str(x)
    if x != x or x in (math.inf, -math.inf):
        raise VBARuntimeError(6)
    if x == 0:
        return "0"
    s = "%.15G" % x
    if "E" in s:
        if 1e-7 <= abs(x) < 1e15:
            s = format(float(s), ".15f").rstrip("0").rstrip(".")
        else:
            mant, exp = s.split("E")
            return f"{mant}E{exp[0]}{exp[1:].zfill(2)}"
    return s


def to_str(v) -> str:
    t = type(v)
    if t is str:
        return v
    if t is int or t is float:
        return num_to_str(v)
    if t is bool:
        return "True" if v else "False"
    if v is EMPTY:
        return ""
    if t is VDate:
        return date_to_str(v)
    if v is NULL:
        raise VBARuntimeError(94)
    if t is VErr:
        return f"Error {v.number}"
    raise VBARuntimeError(13)


def to_bool(v) -> bool:
    t = type(v)
    if t is bool:
        return v
    if t is int or t is float or t is VDate:
        return v != 0
    if v is EMPTY:
        return False
    if t is str:
        low = v.strip().lower()
        if low == "true":
            return True
        if low == "false":
            return False
        n = parse_number(v)
        if n is not None:
            return n != 0
        raise VBARuntimeError(13)
    if v is NULL:
        raise VBARuntimeError(94)
    raise VBARuntimeError(13)


def to_date(v) -> VDate:
    t = type(v)
    if t is VDate:
        return v
    if t is int or t is float:
        return VDate(v)
    if t is bool:
        return VDate(-1.0 if v else 0.0)
    if v is EMPTY:
        return VDate(0.0)
    if t is str:
        d = parse_date(v)
        if d is None:
            n = parse_number(v)
            if n is None:
                raise VBARuntimeError(13)
            return VDate(n)
        return d
    if isinstance(v, (dt.datetime, dt.date, dt.time)):
        return datetime_to_serial(v)
    if v is NULL:
        raise VBARuntimeError(94)
    raise VBARuntimeError(13)


def coerce(v, typ: str | None):
    """Convert a value for storing in a variable of the declared type."""
    if typ is None or typ == "variant" or typ == "any":
        return v
    if typ in INT_TYPES:
        if type(v) is int and typ == "long" and -2147483648 <= v <= 2147483647:
            return v
        n = to_int(v)
        lo, hi = INT_TYPES[typ]
        if not lo <= n <= hi:
            raise VBARuntimeError(6)
        return n
    if typ in FLOAT_TYPES:
        f = to_float(v)
        if typ == "currency":
            f = round(f, 4)
        return f
    if typ == "string":
        return to_str(v)
    if typ == "boolean":
        return to_bool(v)
    if typ == "date":
        return to_date(v)
    return v  # object types are checked by the interpreter


def type_name(v) -> str:
    t = type(v)
    if t is bool:
        return "Boolean"
    if t is int:
        return "Integer" if -32768 <= v <= 32767 else "Long"
    if t is float:
        return "Double"
    if t is str:
        return "String"
    if t is VDate:
        return "Date"
    if v is EMPTY:
        return "Empty"
    if v is NULL:
        return "Null"
    if v is NOTHING:
        return "Nothing"
    if v is MISSING:
        return "Error"
    if t is VErr:
        return "Error"
    if t is VBAArray:
        return (TYPE_DISPLAY.get(v.etype, "Variant") if v.etype else "Variant") + "()"
    if t is VRecord:
        return v.typename
    name = getattr(v, "vba_typename", None)
    if name:
        return name() if callable(name) else name
    return "Object"


TYPE_DISPLAY = {"integer": "Integer", "long": "Long", "longlong": "LongLong", "longptr": "LongPtr", "byte": "Byte",
                "single": "Single", "double": "Double", "currency": "Currency", "decimal": "Decimal",
                "string": "String", "boolean": "Boolean", "date": "Date", "variant": "Variant",
                "object": "Object"}

VAR_TYPES = {"Empty": 0, "Null": 1, "Integer": 2, "Long": 3, "Single": 4, "Double": 5, "Currency": 6, "Date": 7,
             "String": 8, "Object": 9, "Error": 10, "Boolean": 11, "Variant": 12, "Decimal": 14, "Byte": 17,
             "LongLong": 20}


def var_type(v) -> int:
    if isinstance(v, VBAArray):
        base = VAR_TYPES.get(TYPE_DISPLAY.get(v.etype, "Variant"), 12) if v.etype else 12
        return 8192 + base
    name = type_name(v)
    return VAR_TYPES.get(name, 9)


# ---------------------------------------------------------------------- operators

def _numeric_result(x):
    if type(x) is float and (math.isinf(x) or math.isnan(x)):
        raise VBARuntimeError(6)
    return x


def op_add(a, b):
    if a is NULL or b is NULL:
        return NULL
    ta, tb = type(a), type(b)
    if ta is str and tb is str:
        return a + b
    if (ta is str and b is EMPTY) or (tb is str and a is EMPTY):
        return a if ta is str else b
    if ta is VDate or tb is VDate:
        if ta is VDate and tb is VDate:
            return VDate(float(a) + float(b))
        return VDate(to_float(a) + to_float(b))
    return _numeric_result(to_num(a) + to_num(b))


def op_sub(a, b):
    if a is NULL or b is NULL:
        return NULL
    if type(a) is VDate and type(b) is VDate:
        return float(a) - float(b)
    if type(a) is VDate:
        return VDate(float(a) - to_float(b))
    return _numeric_result(to_num(a) - to_num(b))


def op_mul(a, b):
    if a is NULL or b is NULL:
        return NULL
    return _numeric_result(to_num(a) * to_num(b))


def op_div(a, b):
    if a is NULL or b is NULL:
        return NULL
    x, y = to_float(a), to_float(b)
    if y == 0:
        raise VBARuntimeError(6 if x == 0 else 11)
    return _numeric_result(x / y)


def op_idiv(a, b):
    if a is NULL or b is NULL:
        return NULL
    x, y = to_int(a), to_int(b)
    if y == 0:
        raise VBARuntimeError(11)
    q = abs(x) // abs(y)
    return q if (x >= 0) == (y >= 0) else -q


def op_mod(a, b):
    if a is NULL or b is NULL:
        return NULL
    x, y = to_int(a), to_int(b)
    if y == 0:
        raise VBARuntimeError(11)
    r = abs(x) % abs(y)
    return -r if x < 0 else r


def op_pow(a, b):
    if a is NULL or b is NULL:
        return NULL
    x, y = to_float(a), to_float(b)
    try:
        r = x ** y
    except ZeroDivisionError:
        raise VBARuntimeError(5) from None
    except OverflowError:
        raise VBARuntimeError(6) from None
    if isinstance(r, complex):
        raise VBARuntimeError(5)
    return _numeric_result(r)


def op_neg(a):
    if a is NULL:
        return NULL
    if type(a) is VDate:
        return VDate(-float(a))
    return -to_num(a)


def op_concat(a, b):
    if a is NULL and b is NULL:
        return NULL
    return ("" if a is NULL else to_str(a)) + ("" if b is NULL else to_str(b))


def compare(a, b, text: bool = False):
    """-1/0/1 comparing two values, or None when either is Null."""
    if a is NULL or b is NULL:
        return None
    ta, tb = type(a), type(b)
    if ta is str or tb is str:
        if ta is str and tb is str:
            if text:
                a, b = a.lower(), b.lower()
            return (a > b) - (a < b)
        # one string, one other
        s, o, flip = (a, b, False) if ta is str else (b, a, True)
        if o is EMPTY:
            o2 = ""
            if text:
                s = s.lower()
            r = (s > o2) - (s < o2)
            return -r if flip else r
        n = parse_number(s)
        if n is None:
            if type(o) is VDate:
                d = parse_date(s)
                if d is not None:
                    r = (float(d) > float(o)) - (float(d) < float(o))
                    return -r if flip else r
            if type(o) is bool:
                r = (s.lower() > str(o).lower()) - (s.lower() < str(o).lower())
                return -r if flip else r
            r = 1  # numbers sort before strings
            return -r if flip else r
        x, y = float(n), to_float(o)
        r = (x > y) - (x < y)
        return -r if flip else r
    if ta is VErr or tb is VErr:
        if ta is VErr and tb is VErr:
            return (a.number > b.number) - (a.number < b.number)
        raise VBARuntimeError(13)
    x, y = to_num(a), to_num(b)
    return (x > y) - (x < y)


def to_logic(v):
    """Operand of And/Or/Not: booleans stay booleans, numbers are bitwise integers."""
    t = type(v)
    if t is bool:
        return v
    if v is EMPTY:
        return 0
    if t is str:
        low = v.strip().lower()
        if low in ("true", "false"):
            return low == "true"
    return to_int(v)


def _bits(x) -> int:
    return (-1 if x else 0) if type(x) is bool else x


def op_logic(op: str, a, b):
    if a is NULL or b is NULL:
        other = b if a is NULL else a
        if other is NULL:
            return NULL
        o = to_logic(other)
        if op == "and" and _bits(o) == 0:
            return o  # Null And False is False
        if op == "or" and _bits(o) == -1:
            return o  # Null Or True is True
        return NULL
    x, y = to_logic(a), to_logic(b)
    if type(x) is bool and type(y) is bool:
        if op == "and":
            return x and y
        if op == "or":
            return x or y
        if op == "xor":
            return x != y
        if op == "eqv":
            return x == y
        return (not x) or y  # imp
    x, y = _bits(x), _bits(y)
    if op == "and":
        return x & y
    if op == "or":
        return x | y
    if op == "xor":
        return x ^ y
    if op == "eqv":
        return ~(x ^ y)
    return (~x) | y


def op_not(a):
    if a is NULL:
        return NULL
    x = to_logic(a)
    if type(x) is bool:
        return not x
    return ~x


_LIKE_CACHE: dict = {}


def like(s: str, pattern: str, text: bool = False) -> bool:
    key = (pattern, text)
    rx = _LIKE_CACHE.get(key)
    if rx is None:
        out = []
        i, n = 0, len(pattern)
        while i < n:
            ch = pattern[i]
            if ch == "*":
                out.append(".*")
            elif ch == "?":
                out.append(".")
            elif ch == "#":
                out.append(r"\d")
            elif ch == "[":
                j = pattern.find("]", i + 1)
                if j < 0:
                    raise VBARuntimeError(93, "Invalid pattern string")
                body = pattern[i + 1:j]
                neg = body.startswith("!")
                if neg:
                    body = body[1:]
                body = "".join("\\" + c if c in "\\^]" else c for c in body)
                out.append("[" + ("^" if neg else "") + body + "]" if body else ("[^\\s\\S]" if not neg else "."))
                i = j
            else:
                out.append(re.escape(ch))
            i += 1
        rx = re.compile("".join(out) + r"\Z", re.S | (re.I if text else 0))
        _LIKE_CACHE[key] = rx
    return rx.match(s) is not None
