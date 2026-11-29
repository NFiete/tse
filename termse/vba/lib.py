"""The VBA standard library: string, math, date, conversion and interaction functions."""
from __future__ import annotations

import datetime as dt
import math
import random
import re
import time

from .errors import MESSAGES, VBARuntimeError, VBAUnsupported
from .objects import Dictionary, VObject, call_bound
from .values import (
    EMPTY, MISSING, NOTHING, NULL, VBAArray, VDate, VErr, coerce, compare, date_to_str, datetime_to_serial,
    is_numeric, num_to_str, parse_date, parse_number, serial_to_datetime, to_bool, to_date, to_float, to_int,
    to_num, to_str, type_name, var_type,
)

# MsgBox results
VB_OK, VB_CANCEL, VB_ABORT, VB_RETRY, VB_IGNORE, VB_YES, VB_NO = 1, 2, 3, 4, 5, 6, 7

CONSTANTS = {
    "vbcrlf": "\r\n", "vbcr": "\r", "vblf": "\n", "vbnewline": "\r\n", "vbtab": "\t", "vbnullstring": "",
    "vbnullchar": "\0", "vbback": "\b", "vbformfeed": "\f", "vbverticaltab": "\v",
    "vbokonly": 0, "vbokcancel": 1, "vbabortretryignore": 2, "vbyesnocancel": 3, "vbyesno": 4,
    "vbretrycancel": 5, "vbcritical": 16, "vbquestion": 32, "vbexclamation": 48, "vbinformation": 64,
    "vbdefaultbutton1": 0, "vbdefaultbutton2": 256, "vbdefaultbutton3": 512, "vbdefaultbutton4": 768,
    "vbapplicationmodal": 0, "vbsystemmodal": 4096, "vbmsgboxhelpbutton": 16384, "vbmsgboxsetforeground": 65536,
    "vbmsgboxright": 524288, "vbmsgboxrtlreading": 1048576,
    "vbok": 1, "vbcancel": 2, "vbabort": 3, "vbretry": 4, "vbignore": 5, "vbyes": 6, "vbno": 7,
    "vbtrue": -1, "vbfalse": 0, "vbusedefault": -2,
    "vbbinarycompare": 0, "vbtextcompare": 1, "vbdatabasecompare": 2,
    "vbusesystemdayofweek": 0, "vbsunday": 1, "vbmonday": 2, "vbtuesday": 3, "vbwednesday": 4,
    "vbthursday": 5, "vbfriday": 6, "vbsaturday": 7,
    "vbusesystem": 0, "vbfirstjan1": 1, "vbfirstfourdays": 2, "vbfirstfullweek": 3,
    "vbempty": 0, "vbnull": 1, "vbinteger": 2, "vblong": 3, "vbsingle": 4, "vbdouble": 5, "vbcurrency": 6,
    "vbdate": 7, "vbstring": 8, "vbobject": 9, "vberror": 10, "vbboolean": 11, "vbvariant": 12,
    "vbdataobject": 13, "vbdecimal": 14, "vbbyte": 17, "vblonglong": 20, "vbuserdefinedtype": 36,
    "vbarray": 8192,
    "vbblack": 0, "vbred": 255, "vbgreen": 65280, "vbyellow": 65535, "vbblue": 16711680,
    "vbmagenta": 16711935, "vbcyan": 16776960, "vbwhite": 16777215,
    "vbobjecterror": -2147221504,
    "vbuppercase": 1, "vblowercase": 2, "vbpropercase": 3, "vbwide": 4, "vbnarrow": 8, "vbunicode": 64,
    "vbfromunicode": 128,
    "vbgeneraldate": 0, "vblongdate": 1, "vbshortdate": 2, "vblongtime": 3, "vbshorttime": 4,
    "vbget": 2, "vblet": 4, "vbmethod": 1, "vbset": 8,
    "vbnormal": 0, "vbreadonly": 1, "vbhidden": 2, "vbsystem": 4, "vbdirectory": 16, "vbarchive": 32,
    "vbhide": 0, "vbnormalfocus": 1, "vbminimizedfocus": 2, "vbmaximizedfocus": 3,
    "empty": EMPTY, "null": NULL, "nothing": NOTHING,
}

_FIN = {"pmt", "fv", "pv", "nper", "ipmt", "ppmt", "rate", "npv", "irr", "mirr", "ddb", "sln", "syd"}


def _s(v):
    """String argument (Null stays Null)."""
    return v if v is NULL else to_str(v)


class VBALib(VObject):
    """VBA's built-in functions. Unqualified names (Len, MsgBox) resolve here, as does VBA.Len."""

    vba_typename = "VBA"
    vba_lib = True

    def __init__(self, interp):
        self.it = interp
        self.wsf = None  # callable(name, args) -> value: Excel worksheet functions (financial ones)
        self._rnd_last = 0.0

    def vba_get(self, name: str, args: list, kwargs: dict):
        low = name.lower()
        m = getattr(self, "g_" + low, None)
        if m is None:
            if low in _FIN and self.wsf is not None:
                return self.wsf(low.upper(), [self.it.scalar(a) for a in args])
            raise VBAUnsupported(f"The {name} function")
        if low not in _RAW:
            sc = self.it.scalar
            args = [a if a is MISSING or isinstance(a, VBAArray) else sc(a) for a in args]
            kwargs = {k: (v if isinstance(v, VBAArray) else sc(v)) for k, v in kwargs.items()}
        return call_bound(m, args, kwargs)

    def _base(self) -> int:
        fr = self.it.frames
        if fr and fr[-1].inst is not None:
            return fr[-1].inst.module.option_base
        return 0

    # ------------------------------------------------------------ strings
    def g_len(self, expression):
        if expression is NULL:
            return NULL
        return len(to_str(expression))

    g_lenb = g_len

    def g_left(self, string, length):
        if string is NULL:
            return NULL
        n = to_int(length)
        if n < 0:
            raise VBARuntimeError(5)
        return to_str(string)[:n]

    def g_right(self, string, length):
        if string is NULL:
            return NULL
        n = to_int(length)
        if n < 0:
            raise VBARuntimeError(5)
        s = to_str(string)
        return s[len(s) - n:] if n else ""

    def g_mid(self, string, start, length=None):
        if string is NULL:
            return NULL
        s = to_str(string)
        i = to_int(start)
        if i < 1:
            raise VBARuntimeError(5)
        if length is None:
            return s[i - 1:]
        n = to_int(length)
        if n < 0:
            raise VBARuntimeError(5)
        return s[i - 1:i - 1 + n]

    def g_ltrim(self, string):
        return NULL if string is NULL else to_str(string).lstrip(" ")

    def g_rtrim(self, string):
        return NULL if string is NULL else to_str(string).rstrip(" ")

    def g_trim(self, string):
        return NULL if string is NULL else to_str(string).strip(" ")

    def g_ucase(self, string):
        return NULL if string is NULL else to_str(string).upper()

    def g_lcase(self, string):
        return NULL if string is NULL else to_str(string).lower()

    def g_instr(self, *args):
        args = list(args)
        start = 1
        if len(args) >= 3:  # InStr([start, ]string1, string2[, compare])
            start = to_int(args.pop(0))
        if len(args) < 2:
            raise VBARuntimeError(449)
        s1, s2 = args[0], args[1]
        comp = to_int(args[2]) if len(args) > 2 and args[2] is not MISSING else self._comp()
        if s1 is NULL or s2 is NULL:
            return NULL
        if start < 1:
            raise VBARuntimeError(5)
        a, b = to_str(s1), to_str(s2)
        if comp == 1:
            a, b = a.lower(), b.lower()
        if start > len(a):
            return 0
        if b == "":
            return start
        return a.find(b, start - 1) + 1

    def g_instrrev(self, stringcheck, stringmatch, start=-1, compare=0):
        if stringcheck is NULL or stringmatch is NULL:
            return NULL
        a, b = to_str(stringcheck), to_str(stringmatch)
        st = to_int(start)
        if to_int(compare) == 1:
            a, b = a.lower(), b.lower()
        if st == -1:
            st = len(a)
        if st < 1:
            raise VBARuntimeError(5)
        if st > len(a):
            return 0
        if b == "":
            return st
        return a.rfind(b, 0, st) + 1

    def _comp(self) -> int:
        fr = self.it.frames
        return 1 if fr and fr[-1].inst is not None and fr[-1].inst.module.option_compare_text else 0

    def g_replace(self, expression, find, replace, start=1, count=-1, compare=None):
        s = to_str(expression)
        fnd, rep = to_str(find), to_str(replace)
        st = to_int(start)
        cnt = to_int(count)
        comp = self._comp() if compare is None else to_int(compare)
        if st < 1:
            raise VBARuntimeError(5)
        s = s[st - 1:]
        if not fnd or cnt == 0:
            return s
        flags = re.I if comp == 1 else 0
        return re.sub(re.escape(fnd), lambda m: rep, s, count=0 if cnt < 0 else cnt, flags=flags)

    def g_split(self, expression, delimiter=" ", limit=-1, compare=0):
        s = to_str(expression)
        d = to_str(delimiter)
        lim = to_int(limit)
        if s == "":
            return VBAArray([(0, -1)])
        if d == "":
            parts = [s]
        elif to_int(compare) == 1:
            parts = re.split(re.escape(d), s, maxsplit=0 if lim < 0 else max(lim - 1, 0), flags=re.I)
        else:
            parts = s.split(d, -1 if lim < 0 else max(lim - 1, 0))
        if lim == 0:
            return VBAArray([(0, -1)])
        a = VBAArray.from_list(parts, 0)
        a.etype = "string"
        return a

    def g_join(self, sourcearray, delimiter=" "):
        if not isinstance(sourcearray, VBAArray) or sourcearray.ndim > 1:
            raise VBARuntimeError(5)
        return to_str(delimiter).join(to_str(v) for v in sourcearray.data)

    def g_filter(self, sourcearray, match, include=True, compare=0):
        if not isinstance(sourcearray, VBAArray):
            raise VBARuntimeError(13)
        m = to_str(match)
        text = to_int(compare) == 1
        inc = to_bool(include)
        out = []
        for v in sourcearray.data:
            s = to_str(v)
            hit = (m.lower() in s.lower()) if text else (m in s)
            if hit == inc:
                out.append(s)
        return VBAArray.from_list(out, 0) if out else VBAArray([(0, -1)])

    def g_strcomp(self, string1, string2, compare=None):
        if string1 is NULL or string2 is NULL:
            return NULL
        comp = self._comp() if compare is None else to_int(compare)
        a, b = to_str(string1), to_str(string2)
        if comp == 1:
            a, b = a.lower(), b.lower()
        return (a > b) - (a < b)

    def g_strconv(self, string, conversion, lcid=None):
        s = to_str(string)
        c = to_int(conversion)
        if c & 3 == 3:
            return re.sub(r"[^\W_]+", lambda m: m.group(0)[0].upper() + m.group(0)[1:].lower(), s)
        if c & 1:
            return s.upper()
        if c & 2:
            return s.lower()
        return s

    def g_strreverse(self, expression):
        return to_str(expression)[::-1]

    def g_string(self, number, character):
        n = to_int(number)
        if n < 0:
            raise VBARuntimeError(5)
        if isinstance(character, (int, float)) and not isinstance(character, bool):
            ch = chr(to_int(character) % 256)
        else:
            s = to_str(character)
            if not s:
                raise VBARuntimeError(5)
            ch = s[0]
        return ch * n

    def g_space(self, number):
        n = to_int(number)
        if n < 0:
            raise VBARuntimeError(5)
        return " " * n

    def g_chr(self, charcode):
        n = to_int(charcode)
        if not -32768 <= n <= 65535:
            raise VBARuntimeError(5)
        if 128 <= n <= 255:
            try:
                return bytes([n]).decode("cp1252")
            except UnicodeDecodeError:
                return chr(n)
        return chr(n % 65536)

    g_chrw = g_chr

    def g_asc(self, string):
        s = to_str(string)
        if not s:
            raise VBARuntimeError(5)
        try:
            b = s[0].encode("cp1252")
            return b[0]
        except UnicodeEncodeError:
            return ord(s[0])

    def g_ascw(self, string):
        s = to_str(string)
        if not s:
            raise VBARuntimeError(5)
        return ord(s[0])

    def g_ascb(self, string):
        return self.g_asc(string)

    def g_hex(self, number):
        n = to_int(number)
        if n < 0:
            n &= 0xFFFF if n >= -32768 else 0xFFFFFFFF
        return format(n, "X")

    def g_oct(self, number):
        n = to_int(number)
        if n < 0:
            n &= 0xFFFF if n >= -32768 else 0xFFFFFFFF
        return format(n, "o")

    def g_val(self, string):
        s = re.sub(r"[ \t\r\n]", "", to_str(string))
        if s[:2].lower() == "&h":
            m = re.match(r"[0-9a-fA-F]+", s[2:])
            return int(m.group(0), 16) if m else 0
        if s[:2].lower() == "&o":
            m = re.match(r"[0-7]+", s[2:])
            return int(m.group(0), 8) if m else 0
        m = re.match(r"[+-]?(\d+\.?\d*|\.\d+)([eEdD][+-]?\d+)?", s)
        if not m:
            return 0
        t = m.group(0).replace("d", "e").replace("D", "e")
        v = float(t)
        return int(v) if v.is_integer() and abs(v) < 2 ** 53 and "." not in t and "e" not in t.lower() else v

    def g_str(self, number):
        if number is NULL:
            return NULL
        s = to_str(number) if not isinstance(number, str) else to_str(to_num(number))
        if isinstance(number, (int, float)) and not isinstance(number, (bool, VDate)):
            return s if s.startswith("-") else " " + s
        return s

    # ------------------------------------------------------------ conversions
    def g_cstr(self, expression):
        return to_str(expression)

    def g_cint(self, expression):
        return coerce(expression, "integer")

    def g_clng(self, expression):
        return coerce(expression, "long")

    def g_clnglng(self, expression):
        return coerce(expression, "longlong")

    g_clngptr = g_clnglng

    def g_cbyte(self, expression):
        return coerce(expression, "byte")

    def g_cdbl(self, expression):
        return to_float(expression)

    g_csng = g_cdbl
    g_cdec = g_cdbl

    def g_ccur(self, expression):
        return round(to_float(expression), 4)

    def g_cbool(self, expression):
        return to_bool(expression)

    def g_cdate(self, expression):
        return to_date(expression)

    g_cvdate = g_cdate

    def g_cvar(self, expression):
        return expression

    def g_cverr(self, expression):
        return VErr(to_int(expression))

    def g_int(self, number):
        if number is NULL:
            return NULL
        n = to_num(number)
        return n if type(n) is int else float(math.floor(n))

    def g_fix(self, number):
        if number is NULL:
            return NULL
        n = to_num(number)
        return n if type(n) is int else float(math.trunc(n))

    def g_abs(self, number):
        if number is NULL:
            return NULL
        return abs(to_num(number))

    def g_sgn(self, number):
        n = to_num(number)
        return (n > 0) - (n < 0)

    def g_sqr(self, number):
        n = to_float(number)
        if n < 0:
            raise VBARuntimeError(5)
        return math.sqrt(n)

    def g_exp(self, number):
        try:
            return math.exp(to_float(number))
        except OverflowError:
            raise VBARuntimeError(6) from None

    def g_log(self, number):
        n = to_float(number)
        if n <= 0:
            raise VBARuntimeError(5)
        return math.log(n)

    def g_sin(self, number):
        return math.sin(to_float(number))

    def g_cos(self, number):
        return math.cos(to_float(number))

    def g_tan(self, number):
        return math.tan(to_float(number))

    def g_atn(self, number):
        return math.atan(to_float(number))

    def g_round(self, number, numdigitsafterdecimal=0):
        if number is NULL:
            return NULL
        n = to_num(number)
        d = to_int(numdigitsafterdecimal)
        if d < 0:
            raise VBARuntimeError(5)
        if type(n) is int:
            return n
        r = round(n, d)
        return float(r)

    def g_rnd(self, number=None):
        if number is not None and to_float(number) == 0:
            return self._rnd_last
        if number is not None and to_float(number) < 0:
            random.seed(to_float(number))
        self._rnd_last = random.random()
        return self._rnd_last

    def g_randomize(self, number=None):
        random.seed(None if number is None else to_float(number))

    # ------------------------------------------------------------ information
    def g_isnumeric(self, expression):
        return is_numeric(expression)

    def g_isdate(self, expression):
        if isinstance(expression, VDate):
            return True
        if isinstance(expression, str):
            return parse_date(expression) is not None
        return False

    def g_isempty(self, expression):
        return expression is EMPTY

    def g_isnull(self, expression):
        return expression is NULL

    def g_isarray(self, varname):
        return isinstance(varname, VBAArray)

    def g_isobject(self, expression):
        return isinstance(expression, VObject) or expression is NOTHING

    def g_iserror(self, expression):
        return isinstance(expression, VErr)

    def g_ismissing(self, argname):
        return argname is MISSING

    def g_typename(self, varname):
        return type_name(varname)

    def g_vartype(self, varname):
        return var_type(varname)

    def g_lbound(self, arrayname, dimension=1):
        if not isinstance(arrayname, VBAArray):
            raise VBARuntimeError(13)
        return arrayname.lbound(to_int(dimension))

    def g_ubound(self, arrayname, dimension=1):
        if not isinstance(arrayname, VBAArray):
            raise VBARuntimeError(13)
        return arrayname.ubound(to_int(dimension))

    def g_array(self, *arglist):
        base = self._base()
        if not arglist:
            return VBAArray([(base, base - 1)])
        return VBAArray.from_list(list(arglist), base)

    def g_iif(self, expression, truepart, falsepart):
        return truepart if to_bool(expression) else falsepart

    def g_choose(self, index, *choice):
        i = to_int(index)
        if 1 <= i <= len(choice):
            return choice[i - 1]
        return NULL

    def g_switch(self, *pairs):
        for i in range(0, len(pairs) - 1, 2):
            if to_bool(pairs[i]):
                return pairs[i + 1]
        return NULL

    def g_rgb(self, red, green, blue):
        def c(x):
            return max(0, min(255, to_int(x)))

        return c(red) + c(green) * 256 + c(blue) * 65536

    def g_qbcolor(self, color):
        table = [0x000000, 0x800000, 0x008000, 0x808000, 0x000080, 0x800080, 0x008080, 0xC0C0C0,
                 0x808080, 0xFF0000, 0x00FF00, 0xFFFF00, 0x0000FF, 0xFF00FF, 0x00FFFF, 0xFFFFFF]
        n = to_int(color)
        if not 0 <= n <= 15:
            raise VBARuntimeError(5)
        return table[n]

    # ------------------------------------------------------------ dates
    def g_now(self):
        return datetime_to_serial(dt.datetime.now().replace(microsecond=0))

    def g_date(self):
        return datetime_to_serial(dt.date.today())

    def g_time(self):
        n = dt.datetime.now()
        return VDate((n.hour * 3600 + n.minute * 60 + n.second) / 86400)

    def g_timer(self):
        n = dt.datetime.now()
        return n.hour * 3600 + n.minute * 60 + n.second + n.microsecond / 1e6

    def _dt(self, v) -> dt.datetime:
        return serial_to_datetime(to_date(v))

    def g_year(self, date):
        return NULL if date is NULL else self._dt(date).year

    def g_month(self, date):
        return NULL if date is NULL else self._dt(date).month

    def g_day(self, date):
        return NULL if date is NULL else self._dt(date).day

    def g_hour(self, time):
        return NULL if time is NULL else self._dt(time).hour

    def g_minute(self, time):
        return NULL if time is NULL else self._dt(time).minute

    def g_second(self, time):
        return NULL if time is NULL else self._dt(time).second

    def g_weekday(self, date, firstdayofweek=1):
        fd = to_int(firstdayofweek) or 1
        d = self._dt(date)
        sunday_based = (d.weekday() + 1) % 7 + 1  # 1 = Sunday
        return (sunday_based - fd) % 7 + 1

    def g_weekdayname(self, weekday, abbreviate=False, firstdayofweek=1):
        names = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]
        fd = to_int(firstdayofweek) or 1
        i = (to_int(weekday) - 1 + fd - 1) % 7
        n = names[i]
        return n[:3] if to_bool(abbreviate) else n

    def g_monthname(self, month, abbreviate=False):
        m = to_int(month)
        if not 1 <= m <= 12:
            raise VBARuntimeError(5)
        n = dt.date(2000, m, 1).strftime("%B")
        return n[:3] if to_bool(abbreviate) else n

    def g_dateserial(self, year, month, day):
        y, m, d = to_int(year), to_int(month), to_int(day)
        if 0 <= y < 30:
            y += 2000
        elif 30 <= y < 100:
            y += 1900
        y += (m - 1) // 12
        m = (m - 1) % 12 + 1
        try:
            base = dt.datetime(y, m, 1)
        except ValueError:
            raise VBARuntimeError(5) from None
        return datetime_to_serial(base + dt.timedelta(days=d - 1))

    def g_timeserial(self, hour, minute, second):
        secs = to_int(hour) * 3600 + to_int(minute) * 60 + to_int(second)
        return VDate(secs / 86400)

    def g_datevalue(self, date):
        d = to_date(date)
        return VDate(math.trunc(d))

    def g_timevalue(self, time):
        d = to_date(time)
        return VDate(abs(d - math.trunc(d)))

    def g_dateadd(self, interval, number, date):
        iv = to_str(interval).lower()
        n = to_num(number)
        d = self._dt(date)
        base = to_date(date)
        if iv in ("yyyy", "q", "m"):
            months = int(n) * (12 if iv == "yyyy" else 3 if iv == "q" else 1)
            y, m = divmod(d.month - 1 + months, 12)
            year, month = d.year + y, m + 1
            import calendar

            day = min(d.day, calendar.monthrange(year, month)[1])
            nd = d.replace(year=year, month=month, day=day)
            return datetime_to_serial(nd)
        mult = {"y": 1, "d": 1, "w": 1, "ww": 7, "h": 1 / 24, "n": 1 / 1440, "s": 1 / 86400}.get(iv)
        if mult is None:
            raise VBARuntimeError(5)
        if iv in ("h", "n", "s"):
            secs = round(n * mult * 86400)
            return datetime_to_serial(d + dt.timedelta(seconds=secs))
        return VDate(float(base) + int(n) * mult)

    def g_datediff(self, interval, date1, date2, firstdayofweek=1, firstweekofyear=1):
        iv = to_str(interval).lower()
        a, b = self._dt(date1), self._dt(date2)
        if iv == "yyyy":
            return b.year - a.year
        if iv == "q":
            return (b.year - a.year) * 4 + ((b.month - 1) // 3 - (a.month - 1) // 3)
        if iv == "m":
            return (b.year - a.year) * 12 + b.month - a.month
        if iv in ("d", "y"):
            return (b.date() - a.date()).days
        if iv == "w":
            return int((b.date() - a.date()).days / 7)
        if iv == "ww":
            fd = to_int(firstdayofweek) or 1

            def week_start(x):
                wd = ((x.weekday() + 1) % 7 + 1 - fd) % 7
                return x.date() - dt.timedelta(days=wd)

            return (week_start(b) - week_start(a)).days // 7
        if iv == "h":
            return int((b.replace(minute=0, second=0) - a.replace(minute=0, second=0)).total_seconds() // 3600)
        if iv == "n":
            return int((b.replace(second=0) - a.replace(second=0)).total_seconds() // 60)
        if iv == "s":
            return int((b - a).total_seconds())
        raise VBARuntimeError(5)

    def g_datepart(self, interval, date, firstdayofweek=1, firstweekofyear=1):
        iv = to_str(interval).lower()
        d = self._dt(date)
        if iv == "yyyy":
            return d.year
        if iv == "q":
            return (d.month - 1) // 3 + 1
        if iv == "m":
            return d.month
        if iv == "y":
            return d.timetuple().tm_yday
        if iv == "d":
            return d.day
        if iv == "w":
            return self.g_weekday(date, firstdayofweek)
        if iv == "ww":
            jan1 = dt.datetime(d.year, 1, 1)
            fd = to_int(firstdayofweek) or 1
            off = ((jan1.weekday() + 1) % 7 + 1 - fd) % 7
            return (d.timetuple().tm_yday - 1 + off) // 7 + 1
        if iv == "h":
            return d.hour
        if iv == "n":
            return d.minute
        if iv == "s":
            return d.second
        raise VBARuntimeError(5)

    # ------------------------------------------------------------ formatting
    def g_format(self, expression, format=None, firstdayofweek=1, firstweekofyear=1):
        return vba_format(expression, None if format is None else to_str(format))

    def g_formatnumber(self, expression, numdigitsafterdecimal=-1, includeleadingdigit=-2, useparensfornegativenumbers=-2,
                       groupdigits=-2):
        return _format_number(expression, numdigitsafterdecimal, includeleadingdigit,
                              useparensfornegativenumbers, groupdigits, "", "")

    def g_formatcurrency(self, expression, numdigitsafterdecimal=-1, includeleadingdigit=-2,
                         useparensfornegativenumbers=-2, groupdigits=-2):
        return _format_number(expression, numdigitsafterdecimal, includeleadingdigit,
                              useparensfornegativenumbers, groupdigits, "$", "", parens_default=True)

    def g_formatpercent(self, expression, numdigitsafterdecimal=-1, includeleadingdigit=-2,
                        useparensfornegativenumbers=-2, groupdigits=-2):
        return _format_number(to_float(expression) * 100, numdigitsafterdecimal, includeleadingdigit,
                              useparensfornegativenumbers, groupdigits, "", "%")

    def g_formatdatetime(self, date, namedformat=0):
        d = to_date(date)
        n = to_int(namedformat)
        fmt = {0: None, 1: "dddd, mmmm d, yyyy", 2: "m/d/yyyy", 3: "h:mm:ss AM/PM", 4: "hh:mm"}.get(n)
        if fmt is None:
            return date_to_str(d)
        return vba_format(d, fmt)

    # ------------------------------------------------------------ interaction
    def g_msgbox(self, prompt, buttons=0, title=None, helpfile=None, context=None):
        host = self.it.host
        text = to_str(prompt) if prompt is not NULL else "Null"
        t = "Microsoft Excel" if title is None else to_str(title)
        if host is None:
            return VB_OK
        return host.msgbox(text, to_int(buttons), t)

    def g_inputbox(self, prompt, title=None, default="", xpos=None, ypos=None, helpfile=None, context=None):
        host = self.it.host
        if host is None:
            return ""
        r = host.inputbox(to_str(prompt), "Microsoft Excel" if title is None else to_str(title), to_str(default))
        return "" if r is None else r

    def g_doevents(self):
        return 0

    def g_beep(self):
        return EMPTY

    def g_environ(self, expression):
        return ""

    def g_command(self):
        return ""

    def g_err(self):
        return self.it.err

    def g_erl(self):
        return 0

    def g_error(self, errornumber=None):
        if errornumber is None:
            return self.it.err.description
        return MESSAGES.get(to_int(errornumber), "Application-defined or object-defined error")

    def g_createobject(self, cls, servername=None):
        return create_object(to_str(cls))

    def g_getobject(self, pathname=None, cls=None):
        raise VBAUnsupported("GetObject")

    def g_shell(self, pathname, windowstyle=None):
        raise VBAUnsupported("Shell")

    def g_callbyname(self, object, procname, calltype, *args):
        name = to_str(procname)
        ct = to_int(calltype)
        if ct in (4, 8):
            if not args:
                raise VBARuntimeError(449)
            self.it.let_member(object, name, list(args[:-1]), {}, args[-1], ct == 8)
            return EMPTY
        return self.it.call_member(object, name, list(args), {})

    def create_object(self, cls: str):
        return create_object(cls)


_RAW = {"typename", "isobject", "isarray", "ismissing", "callbyname", "iif", "choose", "switch", "array",
        "vartype", "lbound", "ubound", "join", "filter"}


def create_object(cls: str):
    low = cls.lower().strip()
    if low in ("scripting.dictionary", "dictionary"):
        return Dictionary()
    if low in ("vbscript.regexp", "regexp"):
        return RegExp()
    if low in ("collection", "vba.collection"):
        from .objects import Collection

        return Collection()
    raise VBAUnsupported(f"CreateObject(\"{cls}\")")


# ---------------------------------------------------------------------- Format

_NAMED_FORMATS = {
    "general number": "General", "currency": "$#,##0.00;($#,##0.00)", "fixed": "0.00", "standard": "#,##0.00",
    "percent": "0.00%", "scientific": "0.00E+00", "short date": "m/d/yyyy", "medium date": "dd-mmm-yy",
    "long date": "dddd, mmmm d, yyyy", "short time": "hh:mm", "medium time": "hh:mm AM/PM",
    "long time": "h:mm:ss AM/PM",
}


def _excel_serial(d: float) -> float:
    """VBA date serial -> Excel's (which counts a non-existent 1900-02-29)."""
    return d - 1 if 0 < d < 61 else d


def vba_format(value, fmt: str | None) -> str:
    from ..format.numfmt import format_value, is_date_format

    if value is NULL:
        return ""
    if value is EMPTY:
        value = ""
    if fmt is None or fmt == "":
        if isinstance(value, VDate):
            return date_to_str(value)
        return to_str(value)
    low = fmt.lower()
    if low == "general date":
        return date_to_str(to_date(value)) if not isinstance(value, str) or parse_date(value) else to_str(value)
    if low in ("yes/no", "true/false", "on/off"):
        try:
            b = to_bool(value)
        except VBARuntimeError:
            return to_str(value)
        return {"yes/no": ("Yes", "No"), "true/false": ("True", "False"), "on/off": ("On", "Off")}[low][0 if b else 1]
    xfmt = _NAMED_FORMATS.get(low, fmt)
    if isinstance(value, str):
        n = parse_number(value)
        if n is not None:
            value = n
        else:
            d = parse_date(value) if re.search(r"[/:]|[a-z]{3}", value, re.I) else None
            if d is None or not is_date_format(_vba_date_fmt(xfmt)):
                return _format_text(value, xfmt)
            value = d
    if isinstance(value, bool):
        value = -1 if value else 0
    if isinstance(value, VDate) or is_date_format(_vba_date_fmt(xfmt)):
        x = float(to_date(value)) if not isinstance(value, (int, float)) else float(value)
        return format_value(_excel_serial(x), _vba_date_fmt(xfmt))[0]
    if isinstance(value, VErr):
        return f"Error {value.number}"
    if not isinstance(value, (int, float)):
        return to_str(value)
    if xfmt == "General":
        return num_to_str(value)
    return format_value(value, xfmt)[0]


def _vba_date_fmt(fmt: str) -> str:
    """VBA date format codes -> Excel's: n/nn are minutes, ttttt is the long time."""
    out = []
    i = 0
    in_q = False
    while i < len(fmt):
        ch = fmt[i]
        if ch == '"':
            in_q = not in_q
            out.append(ch)
        elif not in_q and ch in "nN":
            j = i
            while j < len(fmt) and fmt[j] in "nN":
                j += 1
            out.append("mm" if j - i >= 2 else "m")
            i = j
            continue
        elif not in_q and fmt[i:i + 5].lower() == "ttttt":
            out.append("h:mm:ss AM/PM")
            i += 5
            continue
        else:
            out.append(ch)
        i += 1
    return "".join(out)


def _format_text(s: str, fmt: str) -> str:
    """Format(text, "@@@-@@") etc.: @ is a character or a space, & a character or nothing,
    > upper case, < lower case, ! fills placeholders left to right."""
    fmt = fmt.split(";")[0]
    upper, lower, left = ">" in fmt, "<" in fmt, "!" in fmt
    core = fmt.replace(">", "").replace("<", "").replace("!", "")
    if upper and not lower:
        s = s.upper()
    elif lower and not upper:
        s = s.lower()
    slots = [i for i, ch in enumerate(core) if ch in "@&"]
    if not slots:
        return core.replace("\\", "").replace('"', "") if core else s
    n = len(slots)
    head = tail = ""
    if len(s) > n:
        if left:
            s, tail = s[:n], s[n:]
        else:
            head, s = s[:len(s) - n], s[len(s) - n:]
    chars = list(s) + [None] * (n - len(s)) if left else [None] * (n - len(s)) + list(s)
    out = []
    k = 0
    for i, ch in enumerate(core):
        if ch in "@&":
            if k == 0:
                out.append(head)
            c = chars[k]
            out.append(c if c is not None else (" " if ch == "@" else ""))
            k += 1
            if k == n:
                out.append(tail)
        else:
            out.append(ch)
    return "".join(out)


def _format_number(value, digits, leading, parens, group, prefix, suffix, parens_default=False) -> str:
    x = to_float(value)
    d = to_int(digits)
    if d == -1:
        d = 2
    grp = to_int(group)
    par = to_int(parens)
    use_par = par == -1 or (par == -2 and parens_default)
    lead = to_int(leading)
    body = f"{abs(x):,.{d}f}" if grp != 0 else f"{abs(x):.{d}f}"
    if lead == 0 and body.startswith("0."):
        body = body[1:]
    neg = x < 0 and float(body.replace(",", "") or 0) != 0
    s = prefix + body + suffix
    if neg:
        s = f"({s})" if use_par else "-" + s
    return s


# ---------------------------------------------------------------------- VBScript.RegExp


def _translate_regex(p: str) -> str:
    # VBScript regex syntax is close to Python's; \$ etc. pass through.
    return p


class RegExp(VObject):
    vba_typename = "IRegExp2"

    def __init__(self):
        self.pattern = ""
        self.glob = False
        self.ignorecase = False
        self.multiline = False

    def _rx(self):
        flags = (re.I if self.ignorecase else 0) | (re.M if self.multiline else 0)
        try:
            return re.compile(_translate_regex(self.pattern), flags)
        except re.error as e:
            raise VBARuntimeError(5017, f"Syntax error in regular expression: {e}") from None

    def g_pattern(self):
        return self.pattern

    def s_pattern(self, v):
        self.pattern = to_str(v)

    def g_global(self):
        return self.glob

    def s_global(self, v):
        self.glob = to_bool(v)

    def g_ignorecase(self):
        return self.ignorecase

    def s_ignorecase(self, v):
        self.ignorecase = to_bool(v)

    def g_multiline(self):
        return self.multiline

    def s_multiline(self, v):
        self.multiline = to_bool(v)

    def g_test(self, sourcestring):
        return self._rx().search(to_str(sourcestring)) is not None

    def g_execute(self, sourcestring):
        s = to_str(sourcestring)
        rx = self._rx()
        ms = list(rx.finditer(s)) if self.glob else [m for m in [rx.search(s)] if m]
        return MatchCollection([Match(m) for m in ms])

    def g_replace(self, sourcestring, replacevar):
        s = to_str(sourcestring)
        rep = to_str(replacevar)

        def sub(m):
            def grp(mm):
                t = mm.group(1)
                if t == "$":
                    return "$"
                if t == "&":
                    return m.group(0)
                if t == "`":
                    return s[:m.start()]
                if t == "'":
                    return s[m.end():]
                n = int(t)
                if n <= (m.re.groups or 0):
                    return m.group(n) or ""
                return "$" + t

            return re.sub(r"\$(\$|&|`|'|\d{1,2})", grp, rep)

        return self._rx().sub(sub, s, count=0 if self.glob else 1)


class MatchCollection(VObject):
    vba_typename = "IMatchCollection2"
    default_member = "item"

    def __init__(self, items):
        self.items = items

    def g_count(self):
        return len(self.items)

    def g_item(self, index):
        i = to_int(index)
        if not 0 <= i < len(self.items):
            raise VBARuntimeError(5)
        return self.items[i]

    def vba_iter(self):
        return iter(self.items)


class Match(VObject):
    vba_typename = "IMatch2"
    default_member = "value"

    def __init__(self, m):
        self.m = m

    def g_value(self):
        return self.m.group(0)

    def g_firstindex(self):
        return self.m.start()

    def g_length(self):
        return len(self.m.group(0))

    def g_submatches(self):
        return SubMatches(self.m)


class SubMatches(VObject):
    vba_typename = "ISubMatches"
    default_member = "item"

    def __init__(self, m):
        self.m = m

    def g_count(self):
        return self.m.re.groups

    def g_item(self, index):
        i = to_int(index)
        if not 0 <= i < self.m.re.groups:
            raise VBARuntimeError(5)
        g = self.m.group(i + 1)
        return EMPTY if g is None else g

    def vba_iter(self):
        return iter([EMPTY if g is None else g for g in self.m.groups()])


__all__ = ["VBALib", "CONSTANTS", "vba_format", "create_object", "time"]
