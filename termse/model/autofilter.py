"""AutoFilter: Excel's per-column filters on a sheet range (`ws.auto_filter`) or a table
(`table.autoFilter`).

openpyxl holds the criteria (`FilterColumn` objects, which round-trip untouched); this module
evaluates them, hides the data rows that don't match and records undo. Rows hidden inside a filter
that has criteria are "filtered" rows (`row_filtered`): SUBTOTAL 1-11 skips them but still counts
rows hidden by hand. As in Excel, editing cells doesn't re-filter; `reapply` does.
"""
from __future__ import annotations

import datetime as dt
import math
from copy import deepcopy
from dataclasses import dataclass, field

from openpyxl.styles import Font, PatternFill
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.utils.cell import range_boundaries
from openpyxl.worksheet.filters import (
    AutoFilter, ColorFilter, CustomFilter, CustomFilters, DateGroupItem, DynamicFilter, FilterColumn, Filters,
    Top10,
)

from ..format.numfmt import format_value, is_date_format
from ..formula.errors import ExcelError
from ..formula.registry import wildcard_regex
from .dates import from_serial, to_serial
from .refs import MAX_ROW, Rect, col_letter
from .undo import UndoEntry

def today() -> dt.date:
    """The date relative date filters use (patched in tests)."""
    return dt.date.today()


# --------------------------------------------------------------------------- locating filters


@dataclass(frozen=True, eq=False)
class Filter:
    sheet: object
    table: str | None  # key in ws.tables, or None for the sheet's own filter
    r1: int  # header row
    c1: int
    r2: int  # last data row
    c2: int

    @property
    def af(self) -> AutoFilter | None:
        ws = self.sheet.ws
        if self.table is None:
            return ws.auto_filter
        t = ws.tables.get(self.table)
        return t.autoFilter if t is not None else None

    @property
    def ncols(self) -> int:
        return self.c2 - self.c1 + 1

    @property
    def data_rows(self) -> range:
        return range(self.r1 + 1, self.r2 + 1)

    def columns(self) -> dict[int, FilterColumn]:
        af = self.af
        if af is None:
            return {}
        return {fc.colId: fc for fc in af.filterColumn if fc.colId is not None and 0 <= fc.colId < self.ncols}

    def column(self, idx: int) -> FilterColumn | None:
        fc = self.columns().get(idx)
        return fc if fc is not None and has_criteria(fc) else None

    @property
    def active(self) -> bool:
        return any(has_criteria(fc) for fc in self.columns().values())

    def contains(self, r: int, c: int) -> bool:
        return self.r1 <= r <= self.r2 and self.c1 <= c <= self.c2

    @property
    def rect(self) -> Rect:
        return Rect(self.r1, self.c1, self.r2, self.c2)


def has_criteria(fc: FilterColumn) -> bool:
    return any(x is not None for x in (fc.filters, fc.customFilters, fc.top10, fc.dynamicFilter,
                                       fc.colorFilter, fc.iconFilter))


def _bounds(ref: str, sheet) -> tuple[int, int, int, int] | None:
    try:
        c1, r1, c2, r2 = range_boundaries(ref)
    except (TypeError, ValueError):
        return None
    if c1 is None or c2 is None:
        return None
    r1 = r1 or 1
    r2 = r2 or max(sheet.max_row, r1)
    return r1, c1, min(r2, MAX_ROW), c2


def filters_of(book, sheet) -> list[Filter]:
    """The sheet's own filter (if any) and every table filter on the sheet."""
    out = []
    af = sheet.ws.auto_filter
    if af is not None and af.ref:
        b = _bounds(af.ref, sheet)
        if b is not None:
            out.append(Filter(sheet, None, *b))
    for hit in book.table_index().by_sheet.get(sheet, ()):
        t = hit.table
        if t.autoFilter is None or not hit.g.hdr:
            continue
        g = hit.g
        out.append(Filter(sheet, t.name, g.r1, g.c1, g.data_r2, g.c2))
    return out


def sheet_filter(book, sheet) -> Filter | None:
    for f in filters_of(book, sheet):
        if f.table is None:
            return f
    return None


def filter_at(book, sheet, r: int, c: int) -> Filter | None:
    for f in filters_of(book, sheet):
        if f.contains(r, c):
            return f
    return None


@dataclass
class Marks:
    """What the grid draws: filter buttons on header cells and the data rows of active filters."""
    buttons: dict = field(default_factory=dict)  # (r, c) -> active (column has criteria)
    spans: list = field(default_factory=list)  # (r1, r2) data rows of filters with criteria


def marks(book, sheet) -> Marks:
    cache = book._af_cache
    af = sheet.ws.auto_filter
    key = (book.filter_gen, id(book.table_index()), id(af), af.ref if af is not None else None)
    hit = cache.get(sheet)
    if hit is not None and hit[0] == key:
        return hit[1]
    m = Marks()
    for f in filters_of(book, sheet):
        cols = f.columns()
        for i in range(f.ncols):
            fc = cols.get(i)
            if fc is not None and (fc.hiddenButton or fc.showButton is False):
                continue
            m.buttons[(f.r1, f.c1 + i)] = fc is not None and has_criteria(fc)
        if f.active:
            m.spans.append((f.r1 + 1, f.r2))
    cache[sheet] = (key, m)
    return m


def row_filtered(book, sheet, r: int) -> bool:
    """Is row r hidden by a filter (hidden and inside the data rows of a filter with criteria)?"""
    if not sheet.row_hidden(r):
        return False
    return any(a <= r <= b for a, b in marks(book, sheet).spans)


# --------------------------------------------------------------------------- cell values


def _text(book, sheet, r: int, c: int, v) -> str:
    """The cell's displayed text, which is what Excel stores in <filter val="...">."""
    if v is None:
        return ""
    if isinstance(v, ExcelError):
        return v.code
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, str):
        return v
    if isinstance(v, (int, float)):
        return format_value(v, sheet.number_format(r, c), book.epoch1904)[0].strip()
    return str(v)


def _is_num(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _is_date(sheet, r: int, c: int, v) -> bool:
    return _is_num(v) and v >= 0 and is_date_format(sheet.number_format(r, c))


def _blank(v) -> bool:
    return v is None or v == ""


class _Col:
    """Values of one filter column, read once."""

    def __init__(self, book, f: Filter, idx: int):
        self.book, self.f, self.c = book, f, f.c1 + idx
        sheet = f.sheet
        self.values = {r: book.get_value(sheet, r, self.c) for r in f.data_rows}
        self._texts: dict = {}

    def text(self, r: int) -> str:
        t = self._texts.get(r)
        if t is None:
            t = self._texts[r] = _text(self.book, self.f.sheet, r, self.c, self.values[r])
        return t

    def is_date(self, r: int) -> bool:
        return _is_date(self.f.sheet, r, self.c, self.values[r])

    def numbers(self) -> list:
        return [v for v in self.values.values() if _is_num(v)]


# --------------------------------------------------------------------------- criteria

_LEVELS = ("year", "month", "day", "hour", "minute", "second")


def _date_item_match(item: DateGroupItem, d: dt.datetime) -> bool:
    try:
        last = _LEVELS.index(item.dateTimeGrouping or "day")
    except ValueError:
        last = 2
    for name in _LEVELS[:last + 1]:
        want = getattr(item, name)
        if want is not None and int(want) != getattr(d, name):
            return False
    return True


def _values_pred(col: _Col, fv: Filters):
    vals = {str(x).strip().lower() for x in (fv.filter or ())}
    blank = bool(fv.blank)
    items = list(fv.dateGroupItem or ())
    epoch = col.book.epoch1904

    def pred(r):
        v = col.values[r]
        if _blank(v):
            return blank
        if items and col.is_date(r):
            d = from_serial(v, epoch)
            if any(_date_item_match(it, d) for it in items):
                return True
        return col.text(r).strip().lower() in vals

    return pred


def _num(s: str):
    try:
        x = float(s)
    except (TypeError, ValueError):
        return None
    return x if math.isfinite(x) else None


def _cmp(op: str, c: int) -> bool:
    return {"equal": c == 0, "notEqual": c != 0, "lessThan": c < 0, "lessThanOrEqual": c <= 0,
            "greaterThan": c > 0, "greaterThanOrEqual": c >= 0}.get(op, False)


def _custom_match(cf: CustomFilter, v, text: str) -> bool:
    op = cf.operator or "equal"
    val = cf.val if cf.val is not None else ""
    if val.strip() == "":  # "(Blanks)" / "(Non blanks)"
        if op == "equal":
            return _blank(v)
        if op == "notEqual":
            return not _blank(v)
        return False
    if _blank(v):
        return op == "notEqual"
    x = _num(val)
    if _is_num(v) and x is not None:
        return _cmp(op, (v > x) - (v < x))
    if op in ("equal", "notEqual"):
        m = wildcard_regex(val).fullmatch(text) is not None
        return m if op == "equal" else not m
    if _is_num(v) or x is not None:
        return False  # numbers and text don't order against each other
    a, b = text.lower(), val.lower()
    return _cmp(op, (a > b) - (a < b))


def _custom_pred(col: _Col, cfs: CustomFilters):
    conds = list(cfs.customFilter or ())
    both = bool(cfs._and)

    def pred(r):
        v = col.values[r]
        t = col.text(r)
        res = [_custom_match(cf, v, t) for cf in conds]
        if not res:
            return True
        return all(res) if both else any(res)

    return pred


def _top10_pred(col: _Col, t: Top10):
    nums = sorted(col.numbers())
    if not nums:
        return lambda r: False
    n = t.val or 0
    if t.percent:
        k = math.floor(len(nums) * n / 100)
    else:
        k = int(n)
    k = max(1, min(k, len(nums)))
    top = t.top is not False
    cut = nums[-k] if top else nums[k - 1]
    t.filterVal = cut

    def pred(r):
        v = col.values[r]
        return _is_num(v) and (v >= cut if top else v <= cut)

    return pred


DYNAMIC_DATES = {
    "today": "Today", "yesterday": "Yesterday", "tomorrow": "Tomorrow",
    "thisWeek": "This Week", "lastWeek": "Last Week", "nextWeek": "Next Week",
    "thisMonth": "This Month", "lastMonth": "Last Month", "nextMonth": "Next Month",
    "thisQuarter": "This Quarter", "lastQuarter": "Last Quarter", "nextQuarter": "Next Quarter",
    "thisYear": "This Year", "lastYear": "Last Year", "nextYear": "Next Year",
    "yearToDate": "Year to Date",
}
QUARTERS = {f"Q{i}": f"Quarter {i}" for i in range(1, 5)}
MONTHS = {f"M{i}": dt.date(2000, i, 1).strftime("%B") for i in range(1, 13)}


def _add_months(d: dt.date, n: int) -> dt.date:
    m = d.month - 1 + n
    return dt.date(d.year + m // 12, m % 12 + 1, 1)


def period(kind: str, day: dt.date) -> tuple[dt.date, dt.date] | None:
    """[start, end) of a relative date filter."""
    one = dt.timedelta(days=1)
    if kind == "today":
        return day, day + one
    if kind == "yesterday":
        return day - one, day
    if kind == "tomorrow":
        return day + one, day + 2 * one
    if kind.endswith("Week"):
        start = day - dt.timedelta(days=(day.weekday() + 1) % 7)  # weeks start on Sunday
        off = {"this": 0, "last": -7, "next": 7}[kind[:-4]]
        start += dt.timedelta(days=off)
        return start, start + 7 * one
    if kind.endswith("Month"):
        start = _add_months(dt.date(day.year, day.month, 1), {"this": 0, "last": -1, "next": 1}[kind[:-5]])
        return start, _add_months(start, 1)
    if kind.endswith("Quarter"):
        q0 = dt.date(day.year, 3 * ((day.month - 1) // 3) + 1, 1)
        start = _add_months(q0, {"this": 0, "last": -3, "next": 3}[kind[:-7]])
        return start, _add_months(start, 3)
    if kind.endswith("Year") and kind != "yearToDate":
        y = day.year + {"this": 0, "last": -1, "next": 1}[kind[:-4]]
        return dt.date(y, 1, 1), dt.date(y + 1, 1, 1)
    if kind == "yearToDate":
        return dt.date(day.year, 1, 1), day + one
    return None


def _dynamic_pred(col: _Col, d: DynamicFilter):
    kind = d.type
    epoch = col.book.epoch1904
    if kind in ("aboveAverage", "belowAverage"):
        nums = col.numbers()
        if not nums:
            return lambda r: False
        avg = sum(nums) / len(nums)
        d.val = avg
        above = kind == "aboveAverage"
        return lambda r: _is_num(col.values[r]) and (col.values[r] > avg if above else col.values[r] < avg)
    if kind in QUARTERS or kind in MONTHS:
        n = int(kind[1:])
        months = set(range(3 * n - 2, 3 * n + 1)) if kind in QUARTERS else {n}

        def pred(r):
            v = col.values[r]
            return _is_num(v) and v >= 1 and from_serial(v, epoch).month in months

        return pred
    span = period(kind, today()) if kind else None
    if span is None:
        return lambda r: True
    a = to_serial(span[0], epoch)
    b = to_serial(span[1], epoch)
    d.val, d.maxVal = float(a), float(b)
    d.valIso = dt.datetime.combine(span[0], dt.time())
    d.maxValIso = dt.datetime.combine(span[1], dt.time())
    return lambda r: _is_num(col.values[r]) and a <= col.values[r] < b


# --- colours

def _resolver(book):
    from ..format.style import StyleResolver

    r = getattr(book, "_af_styles", None)
    if r is None:
        r = book._af_styles = StyleResolver(book.wb)
    return r


def _plain(color) -> bool:
    """openpyxl's default Color() ('00000000'), meaning "no colour given"."""
    return color is None or (getattr(color, "type", None) == "rgb" and color.rgb == "00000000")


def _dxf_color(book, dxf, cell_color: bool) -> str | None:
    from ..format.style import resolve_color

    theme = _resolver(book).theme
    if cell_color:
        fill = dxf.fill if dxf is not None else None
        if fill is None:
            return None
        # dxf fills keep a solid colour in bgColor; accept fgColor too
        for c in (getattr(fill, "bgColor", None), getattr(fill, "fgColor", None)):
            if not _plain(c):
                return (resolve_color(c, theme) or "").upper() or None
        return None
    font = dxf.font if dxf is not None else None
    if font is None or font.color is None:
        return "000000"
    return (resolve_color(font.color, theme) or "000000").upper()


def cell_colors(book, sheet, r: int, c: int) -> tuple[str | None, str]:
    """(fill colour or None, font colour) of a cell, as RRGGBB."""
    lk = _resolver(book).look(sheet.ws._cells.get((r, c)))
    return (lk.bg.upper() if lk.bg else None), (lk.fg.upper() if lk.fg else "000000")


def _color_pred(col: _Col, cf: ColorFilter):
    book = col.book
    try:
        dxf = book.wb._differential_styles[cf.dxfId] if cf.dxfId is not None else None
    except IndexError:
        dxf = None
    fill = cf.cellColor is not False
    want = _dxf_color(book, dxf, fill)
    sheet = col.f.sheet
    return lambda r: cell_colors(book, sheet, r, col.c)[0 if fill else 1] == want


def _predicate(col: _Col, fc: FilterColumn):
    """A row predicate, or None when the criterion can't be evaluated (icon filters)."""
    if fc.filters is not None:
        return _values_pred(col, fc.filters)
    if fc.customFilters is not None:
        return _custom_pred(col, fc.customFilters)
    if fc.top10 is not None:
        return _top10_pred(col, fc.top10)
    if fc.dynamicFilter is not None:
        return _dynamic_pred(col, fc.dynamicFilter)
    if fc.colorFilter is not None:
        return _color_pred(col, fc.colorFilter)
    return None


def evaluate(book, f: Filter) -> dict[int, bool]:
    """row -> hidden, for every data row of the filter."""
    preds, unknown = [], False
    for idx, fc in sorted(f.columns().items()):
        if not has_criteria(fc):
            continue
        p = _predicate(_Col(book, f, idx), fc)
        if p is None:
            unknown = True
        else:
            preds.append(p)
    sheet = f.sheet
    out = {}
    for r in f.data_rows:
        ok = all(p(r) for p in preds)
        if ok and unknown:
            ok = not sheet.row_hidden(r)  # keep what an icon filter (which we can't evaluate) did
        out[r] = not ok
    return out


# --------------------------------------------------------------------------- changes (undo-aware)


def _changed(book, sheet):
    sheet.invalidate_layout()
    book.filter_gen += 1
    book.modified = True
    book.visibility_changed()


def _restore(book, sheet, table, state):
    af, mode, hidden = state
    ws = sheet.ws
    if table is None:
        ws.auto_filter = deepcopy(af) if af is not None else AutoFilter()
    else:
        t = ws.tables.get(table)
        if t is not None:
            t.autoFilter = deepcopy(af)
    ws.sheet_properties.filterMode = mode
    for r, h in hidden.items():
        ws.row_dimensions[r].hidden = h
    _changed(book, sheet)


class _Change:
    """Snapshot a filter before a change; `commit` hides rows and pushes one undo entry."""

    def __init__(self, book, sheet, table):
        self.book, self.sheet, self.table = book, sheet, table
        self.af0 = deepcopy(self._af())
        self.mode0 = sheet.ws.sheet_properties.filterMode

    def _af(self):
        ws = self.sheet.ws
        if self.table is None:
            return ws.auto_filter
        t = ws.tables.get(self.table)
        return t.autoFilter if t is not None else None

    def commit(self, hidden: dict[int, bool], label: str, where: Rect | None):
        book, sheet = self.book, self.sheet
        ws = sheet.ws
        prev = {r: sheet.row_hidden(r) for r in hidden}
        for r, h in hidden.items():
            if prev[r] != h:
                ws.row_dimensions[r].hidden = h
        if self.table is None:
            sf = ws.auto_filter
            ws.sheet_properties.filterMode = True if (sf.ref and any(has_criteria(fc) for fc in sf.filterColumn)) \
                else None
        after = (deepcopy(self._af()), ws.sheet_properties.filterMode, hidden)
        before = (self.af0, self.mode0, prev)
        _changed(book, sheet)
        table = self.table
        book.undo.push(UndoEntry(label, lambda: _restore(book, sheet, table, before),
                                 lambda: _restore(book, sheet, table, after),
                                 (sheet.name, where) if where is not None else None))


def _extend(book, f: Filter) -> Filter:
    """Grow a sheet filter down over the data typed below it, as Excel does when filtering."""
    if f.table is not None:
        return f
    sheet = f.sheet
    r2 = f.r2
    get = book.get_value
    while r2 < sheet.max_row and any(not _blank(get(sheet, r2 + 1, c)) for c in range(f.c1, f.c2 + 1)):
        r2 += 1
    if r2 == f.r2:
        return f
    sheet.ws.auto_filter.ref = f"{col_letter(f.c1)}{f.r1}:{col_letter(f.c2)}{r2}"
    return Filter(sheet, None, f.r1, f.c1, r2, f.c2)


def _refresh(book, f: Filter) -> Filter:
    for g in filters_of(book, f.sheet):
        if g.table == f.table:
            return g
    return f


def counts(f: Filter, hidden: dict[int, bool]) -> tuple[int, int]:
    return sum(1 for h in hidden.values() if not h), len(hidden)


def set_column(book, f: Filter, idx: int, fc: FilterColumn | None, label: str = "Filter") -> tuple[int, int]:
    """Replace (or with None, clear) the criteria of column idx (0-based) and re-filter.
    Returns (rows shown, data rows)."""
    ch = _Change(book, f.sheet, f.table)
    f = _extend(book, _refresh(book, f))
    af = f.af
    keep = [x for x in af.filterColumn if x.colId != idx]
    if fc is not None:
        fc.colId = idx
        keep.append(fc)
    keep.sort(key=lambda x: x.colId if x.colId is not None else -1)
    af.filterColumn = keep
    hidden = evaluate(book, f)
    ch.commit(hidden, label, f.rect)
    return counts(f, hidden)


def reapply(book, f: Filter) -> tuple[int, int]:
    ch = _Change(book, f.sheet, f.table)
    f = _extend(book, _refresh(book, f))
    hidden = evaluate(book, f)
    ch.commit(hidden, "Reapply filter", f.rect)
    return counts(f, hidden)


def clear_all(book, f: Filter) -> tuple[int, int]:
    ch = _Change(book, f.sheet, f.table)
    f = _refresh(book, f)
    f.af.filterColumn = [fc for fc in f.af.filterColumn if not has_criteria(fc)]
    hidden = {r: False for r in f.data_rows}
    ch.commit(hidden, "Clear filters", f.rect)
    return counts(f, hidden)


def remove(book, f: Filter):
    """Turn a filter off: show the rows it hid and drop its buttons."""
    ch = _Change(book, f.sheet, f.table)
    f = _refresh(book, f)
    hidden = {r: False for r in f.data_rows if f.sheet.row_hidden(r)} if f.active else {}
    ws = f.sheet.ws
    if f.table is None:
        ws.auto_filter = AutoFilter()
    else:
        ws.tables[f.table].autoFilter = None
    ch.commit(hidden, "Remove filter", f.rect)


def create(book, sheet, rect: Rect, table: str | None = None) -> Filter | None:
    """Add filter buttons to the header row of rect (or to a table)."""
    ch = _Change(book, sheet, table)
    if table is None:
        ref = f"{col_letter(rect.c1)}{rect.r1}:{col_letter(rect.c2)}{rect.r2}"
        sheet.ws.auto_filter = AutoFilter(ref=ref)
    else:
        from .tables import geom

        t = sheet.ws.tables[table]
        g = geom(t)
        t.autoFilter = AutoFilter(ref=f"{col_letter(g.c1)}{g.r1}:{col_letter(g.c2)}{g.r2 - g.tot}")
    ch.commit({}, "Add filter", rect)
    for f in filters_of(book, sheet):
        if f.table == table:
            return f
    return None


# --------------------------------------------------------------------------- building criteria


def _num_text(x: float) -> str:
    if isinstance(x, float) and x.is_integer():
        x = int(x)
    return repr(x) if isinstance(x, float) else str(x)


@dataclass
class Item:
    text: str  # as displayed; "" for blanks
    sort: tuple
    count: int = 0
    checked: bool = True


@dataclass
class ColumnInfo:
    items: list  # Item, not dates, blanks last
    days: dict  # (y, m, d) -> checked, for date cells
    blanks: Item | None
    kind: str  # "number", "date" or "text": which condition menu to offer
    fills: list  # distinct fill colours (None = no fill)
    fonts: list  # distinct font colours
    rows: int  # data rows
    has_time: bool = False


def column_info(book, f: Filter, idx: int) -> ColumnInfo:
    """The checklist for a column's dropdown: its distinct values, each ticked if the column's
    current criteria let it through."""
    col = _Col(book, f, idx)
    fc = f.column(idx)
    pred = _predicate(col, deepcopy(fc)) if fc is not None else None
    items: dict[str, Item] = {}
    days: dict = {}
    blanks = None
    n_num = n_date = n_text = 0
    fills: dict = {}
    fonts: dict = {}
    has_time = False
    sheet = f.sheet
    epoch = book.epoch1904
    for r, v in col.values.items():
        ok = pred(r) if pred is not None else True
        fill, font = cell_colors(book, sheet, r, col.c)
        fills.setdefault(fill, None)
        fonts.setdefault(font, None)
        if _blank(v):
            if blanks is None:
                blanks = Item("", (9,), 0, ok)
            blanks.count += 1
            continue
        if col.is_date(r):
            n_date += 1
            d = from_serial(v, epoch)
            has_time |= bool(d.hour or d.minute or d.second)
            key = (d.year, d.month, d.day)
            days[key] = days.get(key, False) or ok
            continue
        t = col.text(r)
        low = t.strip().lower()
        it = items.get(low)
        if it is None:
            if _is_num(v):
                n_num += 1
                srt = (0, v)
            elif isinstance(v, str):
                n_text += 1
                srt = (1, low)
            elif isinstance(v, bool):
                srt = (2, v)
            else:
                srt = (3, low)
            it = items[low] = Item(t.strip(), srt, 0, ok)
        elif ok:
            it.checked = True
        it.count += 1
    if n_date and n_date >= max(n_num, n_text):
        kind = "date"
    elif n_num > n_text:
        kind = "number"
    else:
        kind = "text"
    return ColumnInfo(sorted(items.values(), key=lambda i: i.sort), dict(sorted(days.items())), blanks, kind,
                      list(fills), list(fonts), len(col.values), has_time)


def checklist_filter(info: ColumnInfo, texts: set[str], blank: bool, days: set) -> FilterColumn | None:
    """Criteria for the ticked items (texts in lower case); None when everything is ticked."""
    every = (all(i.text.lower() in texts for i in info.items) and (info.blanks is None or blank)
             and all(d in days for d in info.days))
    if every:
        return None
    groups = []
    by_year: dict = {}
    for y, m, d in info.days:
        by_year.setdefault(y, {}).setdefault(m, []).append(d)
    for y, months in by_year.items():
        if all((y, m, d) in days for m, ds in months.items() for d in ds):
            groups.append(DateGroupItem(year=y, dateTimeGrouping="year"))
            continue
        for m, ds in months.items():
            if all((y, m, d) in days for d in ds):
                groups.append(DateGroupItem(year=y, month=m, dateTimeGrouping="month"))
            else:
                groups.extend(DateGroupItem(year=y, month=m, day=d, dateTimeGrouping="day")
                              for d in ds if (y, m, d) in days)
    vals = [i.text for i in info.items if i.text.lower() in texts]
    return FilterColumn(colId=0, filters=Filters(blank=True if blank and info.blanks is not None else None,
                                        filter=vals, dateGroupItem=groups))


# Condition names as Excel's dialog shows them -> (operator, pattern for the value)
CONDITIONS = {
    "equals": ("equal", "{}"),
    "does not equal": ("notEqual", "{}"),
    "is greater than": ("greaterThan", "{}"),
    "is greater than or equal to": ("greaterThanOrEqual", "{}"),
    "is less than": ("lessThan", "{}"),
    "is less than or equal to": ("lessThanOrEqual", "{}"),
    "begins with": ("equal", "{}*"),
    "does not begin with": ("notEqual", "{}*"),
    "ends with": ("equal", "*{}"),
    "does not end with": ("notEqual", "*{}"),
    "contains": ("equal", "*{}*"),
    "does not contain": ("notEqual", "*{}*"),
    "is before": ("lessThan", "{}"),
    "is before or equal to": ("lessThanOrEqual", "{}"),
    "is after": ("greaterThan", "{}"),
    "is after or equal to": ("greaterThanOrEqual", "{}"),
}


def condition(name: str, value) -> CustomFilter:
    """A custom filter for one condition. value is a number (dates as serials) or text."""
    op, pat = CONDITIONS[name]
    if _is_num(value) and pat == "{}":
        return CustomFilter(operator=op, val=_num_text(value))
    s = value if isinstance(value, str) else _num_text(value)
    if pat != "{}":
        s = s.replace("~", "~~").replace("*", "~*").replace("?", "~?")
    return CustomFilter(operator=op, val=pat.format(s))


def custom_filter(conds: list[CustomFilter], both: bool) -> FilterColumn:
    both = both and len(conds) > 1
    return FilterColumn(colId=0, customFilters=CustomFilters(customFilter=conds[:2], _and=True if both else None))


def top10_filter(n: float, top: bool = True, percent: bool = False) -> FilterColumn:
    t = Top10(top=None if top else False, percent=True if percent else None, val=float(n))
    return FilterColumn(colId=0, top10=t)


def dynamic_filter(kind: str) -> FilterColumn:
    return FilterColumn(colId=0, dynamicFilter=DynamicFilter(type=kind))


def color_filter(book, color: str | None, fill: bool = True) -> FilterColumn:
    """Filter on a fill (fill=True) or font colour (RRGGBB; None = no fill)."""
    if fill:
        pf = PatternFill("solid", fgColor="FF" + color, bgColor="FF" + color) if color else PatternFill()
        dxf = DifferentialStyle(fill=pf)
    else:
        dxf = DifferentialStyle(font=Font(color="FF" + (color or "000000")))
    idx = book.wb._differential_styles.add(dxf)
    return FilterColumn(colId=0, colorFilter=ColorFilter(dxfId=idx, cellColor=None if fill else False))


def value_filter(book, sheet, r: int, c: int) -> FilterColumn:
    """Criteria that keep rows with the same value as (r, c) (Filter by selected cell's value)."""
    v = book.get_value(sheet, r, c)
    if _blank(v):
        return FilterColumn(colId=0, filters=Filters(blank=True))
    if _is_date(sheet, r, c, v):
        d = from_serial(v, book.epoch1904)
        return FilterColumn(colId=0, filters=Filters(dateGroupItem=[
            DateGroupItem(year=d.year, month=d.month, day=d.day, dateTimeGrouping="day")]))
    return FilterColumn(colId=0, filters=Filters(filter=[_text(book, sheet, r, c, v).strip()]))


# --------------------------------------------------------------------------- description

_OP_TEXT = {"equal": "=", "notEqual": "<>", "lessThan": "<", "lessThanOrEqual": "<=", "greaterThan": ">",
            "greaterThanOrEqual": ">="}


def describe(fc: FilterColumn | None) -> str:
    if fc is None or not has_criteria(fc):
        return ""
    if fc.filters is not None:
        fv = fc.filters
        parts = list(fv.filter or ())
        for it in fv.dateGroupItem or ():
            g = it.dateTimeGrouping or "day"
            bits = [str(int(getattr(it, n))) for n in _LEVELS[:_LEVELS.index(g) + 1] if getattr(it, n) is not None]
            parts.append("-".join(bits))
        if fv.blank:
            parts.append("(Blanks)")
        more = f" (+{len(parts) - 4} more)" if len(parts) > 4 else ""
        return "Values: " + ", ".join(parts[:4]) + more
    if fc.customFilters is not None:
        cfs = fc.customFilters
        joiner = " and " if cfs._and else " or "
        return joiner.join(f"{_OP_TEXT.get(cf.operator or 'equal', '=')} {cf.val}" for cf in cfs.customFilter)
    if fc.top10 is not None:
        t = fc.top10
        n = _num_text(t.val or 0)
        return f"{'Top' if t.top is not False else 'Bottom'} {n}{' %' if t.percent else ' items'}"
    if fc.dynamicFilter is not None:
        k = fc.dynamicFilter.type or ""
        names = {"aboveAverage": "Above average", "belowAverage": "Below average", **DYNAMIC_DATES, **QUARTERS,
                 **MONTHS}
        return names.get(k, k)
    if fc.colorFilter is not None:
        return "Font colour" if fc.colorFilter.cellColor is False else "Fill colour"
    if fc.iconFilter is not None:
        return "Icon (kept, not editable)"
    return ""
