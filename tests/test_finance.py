"""Financial functions. Expected values are Microsoft's documented examples unless noted."""
import pytest

from termse.formula.errors import DIV0, NUM, VALUE
from termse.formula.parser import to_storage


@pytest.mark.parametrize("formula, expected", [
    # loans and annuities
    ("=PMT(0.08/12,10,10000)", -1037.0320893591),
    ("=PMT(0.08/12,10,10000,0,1)", -1030.1643271779),
    ("=PMT(0.06/12,18*12,0,50000)", -129.0811608679),
    ("=PMT(0,10,1000)", -100),
    ("=FV(0.06/12,10,-200,-500,1)", 2581.4033740601),
    ("=FV(0.12/12,12,-1000)", 12682.5030131788),
    ("=FV(0.11/12,35,-2000,,1)", 82846.2463719170),
    ("=FV(0,10,-100,-1000)", 2000),
    ("=PV(0.08/12,12*20,500,,0)", -59777.1458511878),
    ("=PV(0,12,100)", -1200),
    ("=NPER(0.12/12,-100,-1000,10000,1)", 59.6738656742),
    ("=NPER(0.12/12,-100,-1000,10000)", 60.0821228538),
    ("=NPER(0.12/12,-100,-1000)", -9.5785940398),
    ("=NPER(0,-100,1000)", 10),
    ("=RATE(4*12,-200,8000)", 0.0077014724),
    ("=RATE(4*12,-200,8000)*12", 0.0924176690),
    ("=RATE(10,0,-100,200)", 0.0717734625),
    ("=RATE(10,-100,1000)", 0),
    ("=RATE(360,-600,100000)", 0.0050058250068),
    ("=IRR({-100,50,50})", 0),
    ("=IPMT(0.1/12,1,3*12,8000)", -66.6666666667),
    ("=IPMT(0.1,3,3,8000)", -292.4471299094),
    ("=IPMT(0.1,1,3,8000,0,1)", 0),
    ("=PPMT(0.1/12,1,2*12,2000)", -75.6231860084),
    ("=PPMT(0.08,10,10,200000)", -27598.0534624214),
    ("=PMT(0.1,3,8000,0,1)", -2924.4712990937),
    ("=IPMT(0.1,2,3,8000,0,1)+PPMT(0.1,2,3,8000,0,1)-PMT(0.1,3,8000,0,1)", 0),
    ("=CUMIPMT(0.09/12,30*12,125000,13,24,0)", -11135.2321307508),
    ("=CUMIPMT(0.09/12,30*12,125000,1,1,0)", -937.5),
    ("=CUMPRINC(0.09/12,30*12,125000,13,24,0)", -934.1071234208),
    ("=CUMPRINC(0.09/12,30*12,125000,1,1,0)", -68.2782711862),
    ("=CUMIPMT(0.1,3,8000,1,3,1)+CUMPRINC(0.1,3,8000,1,3,1)", 3 * -2924.4712990937),
    ("=CUMPRINC(0.1,3,8000,1,3,1)", -8000),
    ("=ISPMT(0.1/12,1,3*12,8000000)", -64814.8148148148),
    ("=ISPMT(0.1,1,3,8000000)", -533333.3333333333),
    ("=EFFECT(0.0525,4)", 0.0535426673),
    ("=EFFECT(0.0525,4.9)", 0.0535426673),
    ("=NOMINAL(0.053543,4)", 0.0525003201),
    ("=PDURATION(2.5%,2000,2200)", 3.8598661626),
    ("=PDURATION(0.025/12,1000,1200)", 87.6054764193),
    ("=RRI(96,10000,11000)", 0.0009933073),
    ("=FVSCHEDULE(1,{0.09,0.11,0.1})", 1.33089),
    ("=DOLLARDE(1.02,16)", 1.125),
    ("=DOLLARDE(1.1,32)", 1.3125),
    ("=DOLLARDE(-1.02,16)", -1.125),
    ("=DOLLARFR(1.125,16)", 1.02),
    ("=DOLLARFR(1.125,32)", 1.04),
    # cash flows
    ("=NPV(0.1,-10000,3000,4200,6800)", 1188.4434123352),
    ("=NPV(0.08,8000,9200,10000,12000,14500)+-40000", 1922.0615549315),
    ("=NPV(0.08,8000,9200,10000,12000,14500,-9000)+-40000", -3749.4650870155),
    ("=IRR({-70000,12000,15000,18000,21000,26000})", 0.0866309480),
    ("=IRR({-70000,12000,15000},-0.1)", -0.4435069413),
    ("=MIRR({-120000,39000,30000,21000,37000,46000},0.1,0.12)", 0.1260941303),
    # depreciation
    ("=SLN(30000,7500,10)", 2250),
    ("=SYD(30000,7500,10,1)", 4090.9090909091),
    ("=SYD(30000,7500,10,10)", 409.0909090909),
    ("=DDB(2400,300,10*365,1)", 1.3150684932),
    ("=DDB(2400,300,10*12,1,2)", 40),
    ("=DDB(2400,300,10,1,2)", 480),
    ("=DDB(2400,300,10,1,1.5)", 360),
    ("=DDB(2400,300,10,10)", 22.1225472000),
    ("=DB(1000000,100000,6,1,7)", 186083.3333333333),
    ("=DB(1000000,100000,6,2,7)", 259639.4166666667),
    ("=DB(1000000,100000,6,3,7)", 176814.4427500000),
    ("=DB(1000000,100000,6,4,7)", 120410.6355127500),
    ("=DB(1000000,100000,6,5,7)", 81999.6427841828),
    ("=DB(1000000,100000,6,6,7)", 55841.7567360285),
    ("=DB(1000000,100000,6,7,7)", 15845.0984738481),
    ("=VDB(2400,300,10*365,0,1)", 1.3150684932),
    ("=VDB(2400,300,10*12,0,1)", 40),
    ("=VDB(2400,300,10,0,1)", 480),
    ("=VDB(2400,300,10*12,6,18)", 396.3060533),
    ("=VDB(2400,300,10*12,6,18,1.5)", 311.8089366),
    ("=VDB(2400,300,10,0,0.875,1.5)", 315),
    ("=VDB(2400,300,10,0,10)", 2100),
    ("=VDB(2400,300,10,0,10,2,TRUE)", 2100),
    ("=VDB(2400,0,10,0,10,2,TRUE)", 2400 * (1 - 0.8 ** 10)),
    ("=AMORDEGRC(2400,39679,39813,300,1,0.15,1)", 776),
    ("=AMORLINC(2400,39679,39813,300,1,0.15,1)", 360),
    ("=AMORLINC(2400,39679,39813,300,0,0.15,1)", 131.8032786885),
])
def test_values(ev, formula, expected):
    assert ev(formula) == pytest.approx(expected, rel=1e-9, abs=0 if expected == 0 else 1e-9)


@pytest.mark.parametrize("formula, expected", [
    ("=IRR({-70000,12000,15000,18000,21000})", -0.021),
    ("=MIRR({-120000,39000,30000,21000},0.1,0.12)", -0.048),
    ("=MIRR({-120000,39000,30000,21000,37000,46000},0.1,0.14)", 0.135),
])
def test_documented_to_three_digits(ev, formula, expected):
    assert ev(formula) == pytest.approx(expected, abs=5e-4)


@pytest.mark.parametrize("formula, expected", [
    ("=IPMT(0.1,0,3,8000)", NUM), ("=IPMT(0.1,4,3,8000)", NUM), ("=PPMT(0.1,4,3,8000)", NUM),
    ("=PMT(0.1,0,1000)", NUM), ("=NPER(0.1,-100,10000)", NUM), ("=NPER(0,0,100)", NUM),
    ('=PMT("x",10,100)', VALUE), ('=PMT("0.1",10,100)', pytest.approx(-16.2745394883)),
    ("=RATE(10,100,1000)", NUM), ("=RATE(0,-100,1000)", NUM),
    ("=CUMIPMT(0,360,125000,1,1,0)", NUM), ("=CUMIPMT(0.01,360,125000,0,1,0)", NUM),
    ("=CUMIPMT(0.01,360,125000,2,1,0)", NUM), ("=CUMIPMT(0.01,360,125000,1,1,2)", NUM),
    ("=CUMIPMT(0.01,360,125000,1,361,0)", NUM), ("=CUMPRINC(0.01,360,-1,1,1,0)", NUM),
    ("=EFFECT(0,4)", NUM), ("=EFFECT(0.05,0.5)", NUM), ("=NOMINAL(0.05,0)", NUM),
    ("=PDURATION(0,1,2)", NUM), ("=PDURATION(0.1,-1,2)", NUM), ("=RRI(0,1,2)", NUM), ("=RRI(2,-1,2)", NUM),
    ('=FVSCHEDULE(1,{0.1,"x"})', VALUE), ("=FVSCHEDULE(1,{0.1,TRUE})", VALUE),
    ("=DOLLARDE(1.02,-1)", NUM), ("=DOLLARDE(1.02,0.5)", DIV0), ("=DOLLARFR(1.02,0)", DIV0),
    ("=NPV(-1,100)", DIV0), ("=NPV(0.1,1/0)", DIV0), ('=NPV(0.1,"x")', VALUE),
    ("=IRR({1,2,3})", NUM), ("=IRR({-1,-2})", NUM), ("=MIRR({1,2,3},0.1,0.1)", DIV0),
    ("=SLN(1000,100,0)", DIV0), ("=SYD(1000,100,10,11)", NUM), ("=SYD(1000,100,10,0)", NUM),
    ("=DDB(2400,300,10,11)", NUM), ("=DDB(2400,300,10,0)", NUM), ("=DDB(2400,300,10,1,0)", NUM),
    ("=DB(1000,100,6,8,7)", NUM), ("=DB(1000,100,6,1,13)", NUM), ("=DB(1000,100,0,1)", NUM),
    ("=VDB(2400,300,10,5,4)", NUM), ("=VDB(2400,300,10,0,11)", NUM), ("=VDB(2400,3000,10,0,1)", NUM),
    ("=AMORLINC(2400,39679,39813,300,1,0.15,2)", NUM), ("=AMORLINC(2400,39679,39813,300,1,0,1)", NUM),
    ("=AMORDEGRC(2400,39679,39813,300,1,0.4,1)", NUM), ("=AMORDEGRC(2400,39679,39813,300,1,0.22,1)", NUM),
    ("=AMORDEGRC(2400,39813,39679,300,1,0.15,1)", NUM),
])
def test_errors(ev, formula, expected):
    assert ev(formula) == expected


def test_ranges(ws):
    """Ranges skip text, logical values and blanks; typed arguments count them."""
    for a1, v in [("A1", -10000), ("A2", 3000), ("A3", "text"), ("A5", "TRUE"), ("A6", 4200), ("A7", 6800)]:
        ws[a1] = v
    ws["B1"] = "=NPV(0.1,A1:A7)"
    assert ws["B1"] == pytest.approx(1188.4434123352)
    ws["B2"] = "=NPV(0.1,-10000,3000,TRUE)"
    assert ws["B2"] == pytest.approx(-10000 / 1.1 + 3000 / 1.21 + 1 / 1.331)
    ws["B3"] = "=IRR(A1:A7)"
    ws["B4"] = "=NPV(B3,A2:A7)+A1"
    assert ws["B4"] == pytest.approx(0, abs=1e-6)
    ws["B5"] = "=MIRR(A1:A7,0.1,0.12)-MIRR({-10000,3000,4200,6800},0.1,0.12)"
    assert ws["B5"] == 0
    ws["C1"] = 0.09
    ws["C3"] = 0.1
    ws["B6"] = "=FVSCHEDULE(1,C1:C3)"
    assert ws["B6"] == pytest.approx(1.199)


def test_dated_flows(ws):
    """Microsoft's XNPV/XIRR example."""
    rows = [(-10000, "=DATE(2008,1,1)"), (2750, "=DATE(2008,3,1)"), (4250, "=DATE(2008,10,30)"),
            (3250, "=DATE(2009,2,15)"), (2750, "=DATE(2009,4,1)")]
    for i, (v, d) in enumerate(rows, 1):
        ws[f"A{i}"] = v
        ws[f"B{i}"] = d
    ws["C1"] = "=XNPV(0.09,A1:A5,B1:B5)"
    assert ws["C1"] == pytest.approx(2086.6476020315)
    ws["C2"] = "=XIRR(A1:A5,B1:B5)"
    assert ws["C2"] == pytest.approx(0.3733625335)
    ws["C3"] = "=XNPV(C2,A1:A5,B1:B5)"
    assert ws["C3"] == pytest.approx(0, abs=1e-6)
    # blank rows at the end of both ranges are ignored
    ws["C4"] = "=XIRR(A1:A7,B1:B7)"
    assert ws["C4"] == pytest.approx(0.3733625335)
    ws["C5"] = "=XNPV(0.09,A1:A5,B1:B4)"
    assert ws["C5"] == NUM
    ws["B6"] = "=DATE(2007,1,1)"
    ws["A6"] = 100
    ws["C6"] = "=XNPV(0.09,A1:A6,B1:B6)"
    assert ws["C6"] == NUM
    ws["B6"] = "soon"
    ws["C7"] = "=XNPV(0.09,A1:A6,B1:B6)"
    assert ws["C7"] == VALUE
    ws["C8"] = "=XIRR(A2:A5,B2:B5)"
    assert ws["C8"] == NUM


def test_storage_prefix():
    assert to_storage("=PDURATION(0.1,1,2)+RRI(1,1,2)+PMT(0.1,1,1)") == \
        "=_xlfn.PDURATION(0.1,1,2)+_xlfn.RRI(1,1,2)+PMT(0.1,1,1)"


def test_names_shadow_function_names(ws):
    """Rate and PV are common defined names; they mustn't turn into the RATE and PV functions."""
    from termse.formula.errors import NAME
    from termse.model import names

    b, s = ws.book, ws.sheet
    ws["B1"] = "=PMT(Rate/12,PV,10000)"
    ws["B2"] = "=ABS(Rate)"
    ws["B3"] = "={1,2}*Rate"
    ws["B4"] = "=ISERROR(Rate)"
    assert ws["B1"] == NAME and ws["B2"] == NAME and ws["B3"] == NAME and ws["B4"] is True
    names.set_name(b, "Rate", "0.06", None, s)
    names.set_name(b, "PV", "12", None, s)
    assert ws["B1"] == pytest.approx(-860.6642970708)
    assert ws["B2"] == pytest.approx(0.06)
