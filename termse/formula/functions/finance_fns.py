"""Financial functions: loans and annuities, cash flows, and depreciation."""
from __future__ import annotations

import math
from decimal import ROUND_HALF_UP, Decimal

from ..errors import DIV0, NUM, VALUE, ExcelError, XLError
from ..registry import fn, numbers, scalar_arg, shaped_array
from ..values import is_number, to_bool, to_int, to_number
from .date_fns import YEARFRAC, _serial


def _bad(cond: bool):
    if cond:
        raise XLError(NUM)


def _type(v) -> int:
    """The `type` argument: payments at the end (0) or start (1) of each period."""
    return 1 if to_number(v) else 0


def _round_half_up(x: float, digits: int = 0) -> float:
    return float(Decimal(f"{x:.15g}").quantize(Decimal(1).scaleb(-digits), rounding=ROUND_HALF_UP))


def _newton(fdf, x: float, maxiter: int, tol: float = 1e-7) -> float:
    """Newton's method as Excel uses it for RATE, IRR and XIRR: give up with #NUM! unless
    successive estimates agree to within `tol` after `maxiter` steps. The answer is then
    polished to full precision."""
    for _ in range(maxiter):
        f, d = fdf(x)
        if d == 0 or not math.isfinite(d):
            break
        step = f / d
        x -= step
        if not math.isfinite(x):
            break
        if abs(step) < tol:
            for _ in range(8):
                f, d = fdf(x)
                if d == 0:
                    break
                step = f / d
                x -= step
                if abs(step) <= 1e-15 * max(1.0, abs(x)):
                    break
            if math.isfinite(x):
                return 0.0 if abs(x) < 1e-14 else x  # a root at 0 comes out as about ±1e-17
            break
    raise XLError(NUM)


# ------------------------------------------------------------------ loans and annuities


def _growth(r: float, n: float) -> tuple[float, float]:
    """(1+r)^n and its accurate counterpart (1+r)^n - 1."""
    if r <= -1:
        g = math.pow(1 + r, n)  # ValueError (#NUM!) for a fractional n
        return g, g - 1
    gm1 = math.expm1(n * math.log1p(r))
    return gm1 + 1, gm1


def _annuity(r: float, n: float) -> float:
    """((1+r)^n - 1) / r, the future value of n payments of 1."""
    if r == 0:
        return n
    return _growth(r, n)[1] / r


def _fv(r, n, pmt, pv, t) -> float:
    if r == 0:
        return -(pv + pmt * n)
    g = _growth(r, n)[0]
    return -(pv * g + pmt * (1 + r * t) * _annuity(r, n))


def _pmt(r, n, pv, fv, t) -> float:
    _bad(n == 0)
    if r == 0:
        return -(pv + fv) / n
    g = _growth(r, n)[0]
    return -(fv + pv * g) / ((1 + r * t) * _annuity(r, n))


def _ipmt(r, per, n, pv, fv, t) -> float:
    pmt = _pmt(r, n, pv, fv, t)
    if per == 1:
        ipmt = 0 if t else -pv
    elif t:
        ipmt = _fv(r, per - 2, pmt, pv, 1) - pmt
    else:
        ipmt = _fv(r, per - 1, pmt, pv, 0)
    return ipmt * r


@fn("FV")
def FV(rate, nper, pmt, pv=None, type=None):
    return _fv(to_number(rate), to_number(nper), to_number(pmt), to_number(pv), _type(type))


@fn("PV")
def PV(rate, nper, pmt, fv=None, type=None):
    r, n, p, f, t = to_number(rate), to_number(nper), to_number(pmt), to_number(fv), _type(type)
    if r == 0:
        return -(f + p * n)
    g = _growth(r, n)[0]
    return -(f + p * (1 + r * t) * _annuity(r, n)) / g


@fn("PMT")
def PMT(rate, nper, pv, fv=None, type=None):
    return _pmt(to_number(rate), to_number(nper), to_number(pv), to_number(fv), _type(type))


@fn("NPER")
def NPER(rate, pmt, pv, fv=None, type=None):
    r, p, v, f, t = to_number(rate), to_number(pmt), to_number(pv), to_number(fv), _type(type)
    if r == 0:
        _bad(p == 0)
        return -(v + f) / p
    a = p * (1 + r * t)
    return math.log((a - f * r) / (a + v * r)) / math.log1p(r)


@fn("RATE")
def RATE(nper, pmt, pv, fv=None, type=None, guess=None):
    n, p, v, f, t = to_number(nper), to_number(pmt), to_number(pv), to_number(fv), _type(type)
    _bad(n <= 0)

    def fdf(r):
        if r == 0:
            return v + p * n + f, v * n + p * (t * n + n * (n - 1) / 2)
        _bad(r <= -1)
        g, gm1 = _growth(r, n)
        a = gm1 / r
        g1 = g / (1 + r)  # (1+r)^(n-1)
        if abs(r) < 1e-7:  # avoid cancellation; the slope barely changes this close to 0
            der = v * n + p * (t * n + n * (n - 1) / 2)
        else:
            der = v * n * g1 + p * (t * a + (1 + r * t) * (n * g1 * r - gm1) / (r * r))
        return v * g + p * (1 + r * t) * a + f, der

    # Microsoft documents 20 iterations, but Excel solves loans such as RATE(360,-600,100000)
    # that take Newton's method about 30 steps from the default guess.
    return _newton(fdf, 0.1 if guess is None else to_number(guess), 150)


@fn("IPMT")
def IPMT(rate, per, nper, pv, fv=None, type=None):
    r, k, n = to_number(rate), to_number(per), to_number(nper)
    _bad(k < 1 or k > n)
    return _ipmt(r, k, n, to_number(pv), to_number(fv), _type(type))


@fn("PPMT")
def PPMT(rate, per, nper, pv, fv=None, type=None):
    r, k, n, v, f, t = to_number(rate), to_number(per), to_number(nper), to_number(pv), to_number(fv), _type(type)
    _bad(k < 1 or k > n)
    return _pmt(r, n, v, f, t) - _ipmt(r, k, n, v, f, t)


def _cum_args(rate, nper, pv, start, end, type):
    r, n, v = to_number(rate), to_number(nper), to_number(pv)
    s, e, t = math.floor(to_number(start)), math.floor(to_number(end)), to_number(type)
    _bad(r <= 0 or n <= 0 or v <= 0 or s < 1 or e < s or e > n or t not in (0, 1))
    return r, n, v, s, e, int(t)


@fn("CUMIPMT")
def CUMIPMT(rate, nper, pv, start_period, end_period, type):
    r, n, v, s, e, t = _cum_args(rate, nper, pv, start_period, end_period, type)
    pmt = _pmt(r, n, v, 0, t)
    total = 0.0
    for k in range(s, e + 1):
        if k == 1:
            total += 0 if t else -v
        elif t:
            total += _fv(r, k - 2, pmt, v, 1) - pmt
        else:
            total += _fv(r, k - 1, pmt, v, 0)
    return total * r


@fn("CUMPRINC")
def CUMPRINC(rate, nper, pv, start_period, end_period, type):
    r, n, v, s, e, t = _cum_args(rate, nper, pv, start_period, end_period, type)
    pmt = _pmt(r, n, v, 0, t)
    total = 0.0
    for k in range(s, e + 1):
        if k == 1:
            total += pmt if t else pmt + v * r
        elif t:
            total += pmt - (_fv(r, k - 2, pmt, v, 1) - pmt) * r
        else:
            total += pmt - _fv(r, k - 1, pmt, v, 0) * r
    return total


@fn("ISPMT")
def ISPMT(rate, per, nper, pv):
    return to_number(pv) * to_number(rate) * (to_number(per) / to_number(nper) - 1)


@fn("EFFECT")
def EFFECT(nominal_rate, npery):
    r, n = to_number(nominal_rate), to_int(npery)
    _bad(r <= 0 or n < 1)
    return math.pow(1 + r / n, n) - 1


@fn("NOMINAL")
def NOMINAL(effect_rate, npery):
    r, n = to_number(effect_rate), to_int(npery)
    _bad(r <= 0 or n < 1)
    return (math.pow(1 + r, 1 / n) - 1) * n


@fn("PDURATION")
def PDURATION(rate, pv, fv):
    r, v, f = to_number(rate), to_number(pv), to_number(fv)
    _bad(r <= 0 or v <= 0 or f <= 0)
    return (math.log(f) - math.log(v)) / math.log1p(r)


@fn("RRI")
def RRI(nper, pv, fv):
    n, v, f = to_number(nper), to_number(pv), to_number(fv)
    _bad(n <= 0 or v == 0)
    return math.pow(f / v, 1 / n) - 1


@fn("FVSCHEDULE", kind="raw", min_args=2, max_args=2)
def FVSCHEDULE(ctx, principal, schedule):
    total = to_number(scalar_arg(ctx, principal))
    for v in shaped_array(ctx, schedule).flat():
        if isinstance(v, ExcelError):
            raise XLError(v)
        if v is None:
            continue
        if not is_number(v):
            raise XLError(VALUE)
        total *= 1 + v
    return total


def _fraction(fraction) -> int:
    f = to_int(fraction)
    _bad(f < 0)
    if f == 0:
        raise XLError(DIV0)
    return f


@fn("DOLLARDE")
def DOLLARDE(fractional_dollar, fraction):
    x, f = to_number(fractional_dollar), _fraction(fraction)
    frac, whole = math.modf(x)
    return whole + frac * 10 ** math.ceil(math.log10(f)) / f


@fn("DOLLARFR")
def DOLLARFR(decimal_dollar, fraction):
    x, f = to_number(decimal_dollar), _fraction(fraction)
    frac, whole = math.modf(x)
    return whole + frac * f / 10 ** math.ceil(math.log10(f))


# ------------------------------------------------------------------ cash flows


@fn("NPV", kind="raw", min_args=2, max_args=None)
def NPV(ctx, rate, *values):
    r = to_number(scalar_arg(ctx, rate))
    if r == -1:
        raise XLError(DIV0)
    return sum(v / math.pow(1 + r, i) for i, v in enumerate(numbers(ctx, values), 1))


def _signs(flows) -> bool:
    return any(v > 0 for v in flows) and any(v < 0 for v in flows)


@fn("IRR", kind="raw", min_args=1, max_args=2)
def IRR(ctx, values, guess=None):
    flows = numbers(ctx, [values])
    _bad(not _signs(flows))
    g = scalar_arg(ctx, guess)

    def fdf(r):
        f = d = 0.0
        x = 1 + r
        for i, v in enumerate(flows):
            p = math.pow(x, i)
            f += v / p
            d -= i * v / (p * x)
        return f, d

    return _newton(fdf, 0.1 if g is None else to_number(g), 20)


@fn("MIRR", kind="raw", min_args=3, max_args=3)
def MIRR(ctx, values, finance_rate, reinvest_rate):
    flows = numbers(ctx, [values])
    fr = to_number(scalar_arg(ctx, finance_rate))
    rr = to_number(scalar_arg(ctx, reinvest_rate))
    n = len(flows)
    pos = sum(v / math.pow(1 + rr, i) for i, v in enumerate(flows, 1) if v > 0)
    neg = sum(v / math.pow(1 + fr, i) for i, v in enumerate(flows, 1) if v < 0)
    if pos == 0 or neg == 0:
        raise XLError(DIV0)
    return math.pow(-pos * math.pow(1 + rr, n) / (neg * (1 + fr)), 1 / (n - 1)) - 1


def _dated_flows(ctx, values, dates) -> list[tuple[float, float]]:
    """(amount, years since the first date) pairs for XNPV and XIRR."""
    vals = list(shaped_array(ctx, values).flat())
    days = list(shaped_array(ctx, dates).flat())
    _bad(len(vals) != len(days))
    pairs = []
    for v, d in zip(vals, days):
        for x in (v, d):
            if isinstance(x, ExcelError):
                raise XLError(x)
        if v is None and d is None:  # blank rows at the end of both ranges
            continue
        if not is_number(v) or type(d) is bool or d is None:
            raise XLError(VALUE)
        pairs.append((v, math.floor(_serial(d))))
    _bad(not pairs)
    d0 = pairs[0][1]
    _bad(any(d < d0 for _, d in pairs))
    return [(v, (d - d0) / 365) for v, d in pairs]


def _xnpv(r: float, flows) -> float:
    return sum(v / math.pow(1 + r, t) for v, t in flows)


@fn("XNPV", kind="raw", min_args=3, max_args=3)
def XNPV(ctx, rate, values, dates):
    r = to_number(scalar_arg(ctx, rate))
    flows = _dated_flows(ctx, values, dates)
    _bad(r <= -1)
    return _xnpv(r, flows)


@fn("XIRR", kind="raw", min_args=2, max_args=3)
def XIRR(ctx, values, dates, guess=None):
    flows = _dated_flows(ctx, values, dates)
    _bad(not _signs([v for v, _ in flows]))
    g = scalar_arg(ctx, guess)

    def fdf(r):
        x = 1 + r
        f = d = 0.0
        for v, t in flows:
            p = math.pow(x, t)
            f += v / p
            d -= t * v / (p * x)
        return f, d

    return _newton(fdf, 0.1 if g is None else to_number(g), 100, 1e-8)


# ------------------------------------------------------------------ depreciation


@fn("SLN")
def SLN(cost, salvage, life):
    return (to_number(cost) - to_number(salvage)) / to_number(life)


@fn("SYD")
def SYD(cost, salvage, life, per):
    c, s, n, p = to_number(cost), to_number(salvage), to_number(life), to_number(per)
    _bad(n <= 0 or p <= 0 or p > n)
    return (c - s) * (n - p + 1) * 2 / (n * (n + 1))


def _ddb(cost, salvage, life, period, factor) -> float:
    rate = factor / life
    if rate >= 1:
        rate = 1
        old = cost if period == 1 else 0
    else:
        old = cost * math.pow(1 - rate, period - 1)
    new = cost * math.pow(1 - rate, period)
    return max(old - salvage if new < salvage else old - new, 0)


@fn("DDB")
def DDB(cost, salvage, life, period, factor=None):
    c, s, n, p = to_number(cost), to_number(salvage), to_number(life), to_number(period)
    f = 2 if factor is None else to_number(factor)
    _bad(c < 0 or s < 0 or f <= 0 or s > c or p < 1 or p > n)
    return _ddb(c, s, n, p, f)


@fn("DB")
def DB(cost, salvage, life, period, month=None):
    c, s, n, p = to_number(cost), to_number(salvage), to_number(life), to_number(period)
    m = 12 if month is None else to_number(month)
    _bad(c < 0 or s < 0 or n <= 0 or p <= 0 or m < 1 or m > 12 or p > n + 1 or s > c)
    if c == 0:
        return 0
    rate = _round_half_up(1 - math.pow(s / c, 1 / n), 3)
    first = c * rate * m / 12
    if math.floor(p) == 1:
        return first
    total = first
    dep = 0.0
    for _ in range(2, math.floor(min(n, p)) + 1):
        dep = (c - total) * rate
        total += dep
    if p > n:
        dep = (c - total) * rate * (12 - m) / 12
    return dep


def _vdb_whole(cost, salvage, life, life1, period, factor) -> float:
    """Declining-balance depreciation over `period` periods, switching to straight-line over
    the `life1` periods remaining once that gives more."""
    total = 0.0
    end = math.ceil(period)
    sln = 0.0
    left = cost - salvage
    switched = False
    for i in range(1, end + 1):
        if switched:
            term = sln
        else:
            ddb = _ddb(cost, salvage, life, i, factor)
            sln = left / (life1 - (i - 1))
            if sln > ddb:
                term = sln
                switched = True
            else:
                term = ddb
                left -= ddb
        if i == end:
            term *= period + 1 - end
        total += term
    return total


@fn("VDB")
def VDB(cost, salvage, life, start_period, end_period, factor=None, no_switch=None):
    c, s, n = to_number(cost), to_number(salvage), to_number(life)
    start, end = to_number(start_period), to_number(end_period)
    f = 2 if factor is None else to_number(factor)
    _bad(start < 0 or end < start or end > n or c < 0 or s > c or f <= 0)
    istart, iend = math.floor(start), math.ceil(end)
    if no_switch is not None and to_bool(no_switch):
        total = 0.0
        for i in range(istart + 1, iend + 1):
            term = _ddb(c, s, n, i, f)
            if i == istart + 1:
                term *= min(end, istart + 1) - start
            elif i == iend:
                term *= end + 1 - iend
            total += term
        return total
    part = 0.0
    if start != istart:
        left = c - _vdb_whole(c, s, n, n, istart, f)
        part += (start - istart) * _vdb_whole(left, s, n, n - istart, 1, f)
    if end != iend:
        left = c - _vdb_whole(c, s, n, n, iend - 1, f)
        part += (iend - end) * _vdb_whole(left, s, n, n - (iend - 1), 1, f)
    left = c - _vdb_whole(c, s, n, n, istart, f)
    return _vdb_whole(left, s, n, n - istart, iend - istart, f) - part


def _amor_args(cost, date_purchased, first_period, salvage, period, rate, basis):
    c, s, r = to_number(cost), to_number(salvage), to_number(rate)
    per = to_number(period)
    b = 0 if basis is None else to_int(basis)
    _bad(b not in (0, 1, 3, 4) or r <= 0 or per < 0 or c < 0 or s < 0 or s > c)
    d0, d1 = _serial(date_purchased), _serial(first_period)
    _bad(d0 > d1)
    return c, YEARFRAC(d0, d1, b), s, math.floor(per), r


def _round0(x: float) -> float:
    return math.floor(x + 0.5) if x >= 0 else -math.floor(-x + 0.5)


@fn("AMORLINC")
def AMORLINC(cost, date_purchased, first_period, salvage, period, rate, basis=None):
    c, frac, s, per, r = _amor_args(cost, date_purchased, first_period, salvage, period, rate, basis)
    full = c * r
    first = frac * r * c
    nfull = math.floor((c - s - first) / full)
    if per == 0:
        return first
    if per <= nfull:
        return full
    if per == nfull + 1:
        return c - s - full * nfull - first
    return 0


@fn("AMORDEGRC")
def AMORDEGRC(cost, date_purchased, first_period, salvage, period, rate, basis=None):
    c, frac, s, per, r = _amor_args(cost, date_purchased, first_period, salvage, period, rate, basis)
    life = 1 / r
    _bad(life < 3 or 4 < life < 5)
    r *= 1.5 if life <= 4 else 2 if life <= 6 else 2.5
    dep = _round0(frac * r * c)
    c -= dep
    rest = c - s
    for k in range(per):
        dep = _round0(r * c)
        rest -= dep
        if rest < 0:
            return _round0(c * 0.5) if per - k <= 1 else 0
        c -= dep
    return dep
