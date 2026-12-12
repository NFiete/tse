"""Signatures and one-line descriptions of the worksheet functions, for formula autocomplete and
argument hints. Parameter names follow Excel's tooltips.

Each line is `NAME(params) | description`. Optional parameters are in brackets; `[a, b]` is an
optional group. `...` repeats the group (or parameter) before it, as in
`SUMIFS(sum_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...)`; parameters
after `...` (LAMBDA's calculation) come last however many repeats there are.
"""
from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class Param:
    text: str
    optional: bool


@dataclass(frozen=True)
class Sig:
    name: str
    params: tuple[Param, ...]  # in order; the repeating group is the `repeat` params before `...`
    repeat: int  # size of the repeating group, 0 if the function takes a fixed number of arguments
    ellipsis_at: int  # index in `params` where `...` goes (len(params) without one)
    desc: str

    @property
    def required(self) -> int:
        return sum(1 for p in self.params if not p.optional)

    @property
    def max_args(self) -> int | None:
        return None if self.repeat else len(self.params)

    def param_index(self, arg: int) -> int | None:
        """The parameter to highlight while typing argument number `arg` (0-based)."""
        before = self.ellipsis_at
        if not self.repeat:
            return arg if arg < len(self.params) else None
        if arg < before:
            return arg
        return before - self.repeat + (arg - before) % self.repeat

    def parts(self) -> list[str]:
        """The pieces of the signature as displayed (parameters, `...`), without separators."""
        out = []
        for i, p in enumerate(self.params):
            if i == self.ellipsis_at and self.repeat:
                out.append("...")
            out.append(f"[{p.text}]" if p.optional else p.text)
        if self.repeat and self.ellipsis_at == len(self.params):
            out.append("...")
        return out


def _parse_line(line: str) -> Sig:
    head, _, desc = line.partition("|")
    head = head.strip()
    name, _, rest = head.partition("(")
    body = rest[:-1].strip()
    params: list[Param] = []
    repeat = 0
    ellipsis_at = -1
    last_group = 0
    items: list[str] = []
    depth = 0
    cur = ""
    for ch in body:
        if ch == "[":
            depth += 1
        elif ch == "]":
            depth -= 1
        if ch == "," and depth == 0:
            items.append(cur.strip())
            cur = ""
        else:
            cur += ch
    if cur.strip():
        items.append(cur.strip())
    for item in items:
        if item == "...":
            repeat = last_group
            ellipsis_at = len(params)
            continue
        if item.startswith("["):
            inner = [s.strip() for s in item[1:-1].split(",")]
            params.extend(Param(s, True) for s in inner)
            last_group = len(inner)
        else:
            params.append(Param(item, False))
            last_group = 1
    if ellipsis_at < 0:
        ellipsis_at = len(params)
    return Sig(name.strip(), tuple(params), repeat, ellipsis_at, desc.strip())


_DATA = """
ABS(number) | Absolute value of a number
ACOS(number) | Arccosine of a number, in radians
AGGREGATE(function_num, options, ref1, [ref2], ...) | An aggregate (SUM, LARGE, …) that can skip errors and hidden rows
ASIN(number) | Arcsine of a number, in radians
ATAN(number) | Arctangent of a number, in radians
ATAN2(x_num, y_num) | Arctangent of the point (x, y), in radians
CEILING(number, [significance]) | Rounds a number up to the nearest multiple of significance
CEILING.MATH(number, [significance], [mode]) | Rounds a number up to the nearest integer or multiple of significance
CEILING.PRECISE(number, [significance]) | Rounds a number up to a multiple of significance, whatever its sign
COMBIN(number, number_chosen) | Number of combinations of a given size
COS(number) | Cosine of an angle in radians
COSH(number) | Hyperbolic cosine of a number
DEGREES(angle) | Converts radians to degrees
EVEN(number) | Rounds a number away from zero to the nearest even integer
EXP(number) | e raised to the power of a number
FACT(number) | Factorial of a number
FLOOR(number, [significance]) | Rounds a number down to the nearest multiple of significance
FLOOR.MATH(number, [significance], [mode]) | Rounds a number down to the nearest integer or multiple of significance
FLOOR.PRECISE(number, [significance]) | Rounds a number down to a multiple of significance, whatever its sign
GCD(number1, [number2], ...) | Greatest common divisor
INT(number) | Rounds a number down to the nearest integer
ISO.CEILING(number, [significance]) | Rounds a number up to a multiple of significance, whatever its sign
LCM(number1, [number2], ...) | Least common multiple
LN(number) | Natural logarithm of a number
LOG(number, [base]) | Logarithm of a number to a base (10 by default)
LOG10(number) | Base-10 logarithm of a number
MOD(number, divisor) | Remainder after division
MROUND(number, multiple) | Rounds a number to the nearest multiple
ODD(number) | Rounds a number away from zero to the nearest odd integer
PERCENTOF(data_subset, data_all) | The sum of a subset as a fraction of the sum of all the data
PERMUT(number, number_chosen) | Number of permutations of a given size
PI() | The value of pi
POWER(number, power) | A number raised to a power
PRODUCT(number1, [number2], ...) | Multiplies its arguments
QUOTIENT(numerator, denominator) | Integer part of a division
RADIANS(angle) | Converts degrees to radians
RAND() | A random number between 0 and 1
RANDBETWEEN(bottom, top) | A random integer between two numbers
ROUND(number, num_digits) | Rounds a number to a number of digits
ROUNDDOWN(number, num_digits) | Rounds a number toward zero
ROUNDUP(number, num_digits) | Rounds a number away from zero
SIGN(number) | Sign of a number: 1, 0 or -1
SIN(number) | Sine of an angle in radians
SINH(number) | Hyperbolic sine of a number
SQRT(number) | Square root of a number
SUBTOTAL(function_num, ref1, [ref2], ...) | A subtotal (SUM, AVERAGE, …) that skips other subtotals
SUM(number1, [number2], ...) | Adds its arguments
SUMIF(range, criteria, [sum_range]) | Adds the cells that meet a condition
SUMIFS(sum_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...) | Adds the cells that meet all the conditions
SUMPRODUCT(array1, [array2], ...) | Sum of the products of corresponding array items
SUMSQ(number1, [number2], ...) | Sum of the squares of its arguments
TAN(number) | Tangent of an angle in radians
TANH(number) | Hyperbolic tangent of a number
TRUNC(number, [num_digits]) | Truncates a number by removing its fractional part

AVEDEV(number1, [number2], ...) | Average absolute deviation from the mean
AVERAGE(number1, [number2], ...) | Average of its arguments
AVERAGEA(value1, [value2], ...) | Average, counting text as 0 and TRUE as 1
AVERAGEIF(range, criteria, [average_range]) | Average of the cells that meet a condition
AVERAGEIFS(average_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...) | Average of the cells that meet all the conditions
BINOM.DIST(number_s, trials, probability_s, cumulative) | Binomial distribution probability
BINOMDIST(number_s, trials, probability_s, cumulative) | Binomial distribution probability (legacy)
CORREL(array1, array2) | Correlation coefficient of two data sets
COUNT(value1, [value2], ...) | Counts the numbers
COUNTA(value1, [value2], ...) | Counts the cells that aren't empty
COUNTBLANK(range) | Counts the empty cells in a range
COUNTIF(range, criteria) | Counts the cells that meet a condition
COUNTIFS(criteria_range1, criteria1, [criteria_range2, criteria2], ...) | Counts the cells that meet all the conditions
COVAR(array1, array2) | Population covariance (legacy)
COVARIANCE.P(array1, array2) | Population covariance
COVARIANCE.S(array1, array2) | Sample covariance
DEVSQ(number1, [number2], ...) | Sum of squared deviations from the mean
FISHER(x) | Fisher transformation
FISHERINV(y) | Inverse of the Fisher transformation
FORECAST(x, known_y's, known_x's) | Predicts a value along a linear trend (legacy)
FORECAST.LINEAR(x, known_y's, known_x's) | Predicts a value along a linear trend
FREQUENCY(data_array, bins_array) | How many values fall in each bin, as a vertical array
GEOMEAN(number1, [number2], ...) | Geometric mean
HARMEAN(number1, [number2], ...) | Harmonic mean
INTERCEPT(known_y's, known_x's) | Where the linear regression line crosses the y axis
KURT(number1, [number2], ...) | Kurtosis of a data set
LARGE(array, k) | The k-th largest value
MAX(number1, [number2], ...) | Largest value
MAXA(value1, [value2], ...) | Largest value, counting text as 0 and TRUE as 1
MAXIFS(max_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...) | Largest value among the cells that meet all the conditions
MEDIAN(number1, [number2], ...) | Median of its arguments
MIN(number1, [number2], ...) | Smallest value
MINA(value1, [value2], ...) | Smallest value, counting text as 0 and TRUE as 1
MINIFS(min_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...) | Smallest value among the cells that meet all the conditions
MODE(number1, [number2], ...) | Most frequent value (legacy)
MODE.MULT(number1, [number2], ...) | The most frequent values, as a vertical array
MODE.SNGL(number1, [number2], ...) | Most frequent value
PEARSON(array1, array2) | Pearson correlation coefficient
PERCENTILE(array, k) | The k-th percentile, k from 0 to 1 inclusive (legacy)
PERCENTILE.EXC(array, k) | The k-th percentile, k from 0 to 1 exclusive
PERCENTILE.INC(array, k) | The k-th percentile, k from 0 to 1 inclusive
PERCENTRANK(array, x, [significance]) | Rank of a value as a percentage of the data set (legacy)
PERCENTRANK.EXC(array, x, [significance]) | Rank of a value as a percentage, 0 to 1 exclusive
PERCENTRANK.INC(array, x, [significance]) | Rank of a value as a percentage, 0 to 1 inclusive
PERMUTATIONA(number, number_chosen) | Number of permutations, with repetition
PROB(x_range, prob_range, lower_limit, [upper_limit]) | Probability that values lie between two limits
QUARTILE(array, quart) | Quartile of a data set (legacy)
QUARTILE.EXC(array, quart) | Quartile of a data set, percentiles 0 to 1 exclusive
QUARTILE.INC(array, quart) | Quartile of a data set, percentiles 0 to 1 inclusive
RANK(number, ref, [order]) | Rank of a number in a list (legacy)
RANK.AVG(number, ref, [order]) | Rank of a number in a list; ties get the average rank
RANK.EQ(number, ref, [order]) | Rank of a number in a list; ties get the top rank
RSQ(known_y's, known_x's) | Square of the Pearson correlation coefficient
SKEW(number1, [number2], ...) | Skewness of a distribution
SKEW.P(number1, [number2], ...) | Skewness of a population
SLOPE(known_y's, known_x's) | Slope of the linear regression line
SMALL(array, k) | The k-th smallest value
STDEV(number1, [number2], ...) | Sample standard deviation (legacy)
STDEV.P(number1, [number2], ...) | Population standard deviation
STDEV.S(number1, [number2], ...) | Sample standard deviation
STDEVA(value1, [value2], ...) | Sample standard deviation, counting text as 0 and TRUE as 1
STDEVP(number1, [number2], ...) | Population standard deviation (legacy)
STDEVPA(value1, [value2], ...) | Population standard deviation, counting text as 0 and TRUE as 1
STEYX(known_y's, known_x's) | Standard error of the predicted y values
TRIMMEAN(array, percent) | Mean of the interior of a data set
VAR(number1, [number2], ...) | Sample variance (legacy)
VAR.P(number1, [number2], ...) | Population variance
VAR.S(number1, [number2], ...) | Sample variance
VARA(value1, [value2], ...) | Sample variance, counting text as 0 and TRUE as 1
VARP(number1, [number2], ...) | Population variance (legacy)
VARPA(value1, [value2], ...) | Population variance, counting text as 0 and TRUE as 1

BETA.DIST(x, alpha, beta, cumulative, [A], [B]) | Beta distribution
BETA.INV(probability, alpha, beta, [A], [B]) | Inverse of the cumulative beta distribution
BETADIST(x, alpha, beta, [A], [B]) | Cumulative beta distribution (legacy)
BETAINV(probability, alpha, beta, [A], [B]) | Inverse of the cumulative beta distribution (legacy)
BINOM.DIST.RANGE(trials, probability_s, number_s, [number_s2]) | Probability of a number (or range) of successes
BINOM.INV(trials, probability_s, alpha) | Smallest value whose cumulative binomial distribution is at least alpha
CHIDIST(x, deg_freedom) | Right-tailed chi-squared distribution (legacy)
CHIINV(probability, deg_freedom) | Inverse of the right-tailed chi-squared distribution (legacy)
CHISQ.DIST(x, deg_freedom, cumulative) | Left-tailed chi-squared distribution
CHISQ.DIST.RT(x, deg_freedom) | Right-tailed chi-squared distribution
CHISQ.INV(probability, deg_freedom) | Inverse of the left-tailed chi-squared distribution
CHISQ.INV.RT(probability, deg_freedom) | Inverse of the right-tailed chi-squared distribution
CHISQ.TEST(actual_range, expected_range) | Chi-squared test for independence
CHITEST(actual_range, expected_range) | Chi-squared test for independence (legacy)
CONFIDENCE(alpha, standard_dev, size) | Confidence interval for a population mean, normal distribution (legacy)
CONFIDENCE.NORM(alpha, standard_dev, size) | Confidence interval for a population mean, normal distribution
CONFIDENCE.T(alpha, standard_dev, size) | Confidence interval for a population mean, Student's t distribution
CRITBINOM(trials, probability_s, alpha) | Smallest value whose cumulative binomial distribution is at least alpha (legacy)
EXPON.DIST(x, lambda, cumulative) | Exponential distribution
EXPONDIST(x, lambda, cumulative) | Exponential distribution (legacy)
F.DIST(x, deg_freedom1, deg_freedom2, cumulative) | Left-tailed F distribution
F.DIST.RT(x, deg_freedom1, deg_freedom2) | Right-tailed F distribution
F.INV(probability, deg_freedom1, deg_freedom2) | Inverse of the left-tailed F distribution
F.INV.RT(probability, deg_freedom1, deg_freedom2) | Inverse of the right-tailed F distribution
F.TEST(array1, array2) | F-test: two-tailed probability that the variances don't differ
FDIST(x, deg_freedom1, deg_freedom2) | Right-tailed F distribution (legacy)
FINV(probability, deg_freedom1, deg_freedom2) | Inverse of the right-tailed F distribution (legacy)
FTEST(array1, array2) | F-test (legacy)
GAMMA(x) | Gamma function value
GAMMA.DIST(x, alpha, beta, cumulative) | Gamma distribution
GAMMA.INV(probability, alpha, beta) | Inverse of the cumulative gamma distribution
GAMMADIST(x, alpha, beta, cumulative) | Gamma distribution (legacy)
GAMMAINV(probability, alpha, beta) | Inverse of the cumulative gamma distribution (legacy)
GAMMALN(x) | Natural logarithm of the gamma function
GAMMALN.PRECISE(x) | Natural logarithm of the gamma function
GAUSS(z) | Probability that a standard normal value is between the mean and z standard deviations from it
HYPGEOM.DIST(sample_s, number_sample, population_s, number_pop, cumulative) | Hypergeometric distribution
HYPGEOMDIST(sample_s, number_sample, population_s, number_pop) | Hypergeometric distribution (legacy)
LOGINV(probability, mean, standard_dev) | Inverse of the cumulative lognormal distribution (legacy)
LOGNORM.DIST(x, mean, standard_dev, cumulative) | Lognormal distribution
LOGNORM.INV(probability, mean, standard_dev) | Inverse of the cumulative lognormal distribution
LOGNORMDIST(x, mean, standard_dev) | Cumulative lognormal distribution (legacy)
NEGBINOM.DIST(number_f, number_s, probability_s, cumulative) | Negative binomial distribution
NEGBINOMDIST(number_f, number_s, probability_s) | Negative binomial distribution (legacy)
NORM.DIST(x, mean, standard_dev, cumulative) | Normal distribution
NORM.INV(probability, mean, standard_dev) | Inverse of the cumulative normal distribution
NORM.S.DIST(z, cumulative) | Standard normal distribution
NORM.S.INV(probability) | Inverse of the cumulative standard normal distribution
NORMDIST(x, mean, standard_dev, cumulative) | Normal distribution (legacy)
NORMINV(probability, mean, standard_dev) | Inverse of the cumulative normal distribution (legacy)
NORMSDIST(z) | Cumulative standard normal distribution (legacy)
NORMSINV(probability) | Inverse of the cumulative standard normal distribution (legacy)
PHI(x) | Density of the standard normal distribution
POISSON(x, mean, cumulative) | Poisson distribution (legacy)
POISSON.DIST(x, mean, cumulative) | Poisson distribution
STANDARDIZE(x, mean, standard_dev) | Normalized value (z-score)
T.DIST(x, deg_freedom, cumulative) | Left-tailed Student's t distribution
T.DIST.2T(x, deg_freedom) | Two-tailed Student's t distribution
T.DIST.RT(x, deg_freedom) | Right-tailed Student's t distribution
T.INV(probability, deg_freedom) | Left-tailed inverse of Student's t distribution
T.INV.2T(probability, deg_freedom) | Two-tailed inverse of Student's t distribution
T.TEST(array1, array2, tails, type) | Probability from Student's t-test
TDIST(x, deg_freedom, tails) | Student's t distribution (legacy)
TINV(probability, deg_freedom) | Two-tailed inverse of Student's t distribution (legacy)
TTEST(array1, array2, tails, type) | Probability from Student's t-test (legacy)
WEIBULL(x, alpha, beta, cumulative) | Weibull distribution (legacy)
WEIBULL.DIST(x, alpha, beta, cumulative) | Weibull distribution
Z.TEST(array, x, [sigma]) | One-tailed probability of a z-test
ZTEST(array, x, [sigma]) | One-tailed probability of a z-test (legacy)

DAVERAGE(database, field, criteria) | Average of the database records that match the criteria
DCOUNT(database, field, criteria) | Counts the numbers in matching database records
DCOUNTA(database, field, criteria) | Counts the non-empty cells in matching database records
DGET(database, field, criteria) | The single value of a field in the record that matches the criteria
DMAX(database, field, criteria) | Largest value in matching database records
DMIN(database, field, criteria) | Smallest value in matching database records
DPRODUCT(database, field, criteria) | Product of the values in matching database records
DSTDEV(database, field, criteria) | Sample standard deviation of matching database records
DSTDEVP(database, field, criteria) | Population standard deviation of matching database records
DSUM(database, field, criteria) | Sum of the values in matching database records
DVAR(database, field, criteria) | Sample variance of matching database records
DVARP(database, field, criteria) | Population variance of matching database records

DATE(year, month, day) | The date with the given year, month and day
DATEDIF(start_date, end_date, unit) | Days, months or years between two dates ("D", "M", "Y", "MD", "YM", "YD")
DATEVALUE(date_text) | Converts a date written as text to a date
DAY(serial_number) | Day of the month, 1 to 31
DAYS(end_date, start_date) | Number of days between two dates
EDATE(start_date, months) | The date a number of months before or after a date
EOMONTH(start_date, months) | Last day of the month a number of months before or after a date
HOUR(serial_number) | Hour, 0 to 23
ISOWEEKNUM(date) | ISO week number of the year
MINUTE(serial_number) | Minute, 0 to 59
MONTH(serial_number) | Month, 1 to 12
NETWORKDAYS(start_date, end_date, [holidays]) | Number of working days between two dates
NOW() | The current date and time
SECOND(serial_number) | Second, 0 to 59
TIME(hour, minute, second) | The time with the given hour, minute and second
TIMEVALUE(time_text) | Converts a time written as text to a time
TODAY() | Today's date
WEEKDAY(serial_number, [return_type]) | Day of the week, 1 (Sunday) to 7 by default
WEEKNUM(serial_number, [return_type]) | Week number of the year
WORKDAY(start_date, days, [holidays]) | The date a number of working days before or after a date
YEAR(serial_number) | Year of a date
YEARFRAC(start_date, end_date, [basis]) | Fraction of a year between two dates

BESSELI(x, n) | Modified Bessel function In(x)
BESSELJ(x, n) | Bessel function Jn(x)
BESSELK(x, n) | Modified Bessel function Kn(x)
BESSELY(x, n) | Bessel function Yn(x)
BIN2DEC(number) | Converts binary to decimal
BIN2HEX(number, [places]) | Converts binary to hexadecimal
BIN2OCT(number, [places]) | Converts binary to octal
BITAND(number1, number2) | Bitwise AND of two numbers
BITLSHIFT(number, shift_amount) | A number shifted left by a number of bits
BITOR(number1, number2) | Bitwise OR of two numbers
BITRSHIFT(number, shift_amount) | A number shifted right by a number of bits
BITXOR(number1, number2) | Bitwise exclusive OR of two numbers
COMPLEX(real_num, i_num, [suffix]) | Builds a complex number from real and imaginary parts
CONVERT(number, from_unit, to_unit) | Converts a number from one unit of measurement to another
DEC2BIN(number, [places]) | Converts decimal to binary
DEC2HEX(number, [places]) | Converts decimal to hexadecimal
DEC2OCT(number, [places]) | Converts decimal to octal
DELTA(number1, [number2]) | 1 if two numbers are equal, else 0
ERF(lower_limit, [upper_limit]) | Error function
ERF.PRECISE(x) | Error function
ERFC(x) | Complementary error function
ERFC.PRECISE(x) | Complementary error function
GESTEP(number, [step]) | 1 if a number is at least step, else 0
HEX2BIN(number, [places]) | Converts hexadecimal to binary
HEX2DEC(number) | Converts hexadecimal to decimal
HEX2OCT(number, [places]) | Converts hexadecimal to octal
IMABS(inumber) | Absolute value (modulus) of a complex number
IMAGINARY(inumber) | Imaginary coefficient of a complex number
IMARGUMENT(inumber) | Argument (angle) of a complex number, in radians
IMCONJUGATE(inumber) | Complex conjugate
IMCOS(inumber) | Cosine of a complex number
IMCOSH(inumber) | Hyperbolic cosine of a complex number
IMCOT(inumber) | Cotangent of a complex number
IMCSC(inumber) | Cosecant of a complex number
IMCSCH(inumber) | Hyperbolic cosecant of a complex number
IMDIV(inumber1, inumber2) | Quotient of two complex numbers
IMEXP(inumber) | Exponential of a complex number
IMLN(inumber) | Natural logarithm of a complex number
IMLOG10(inumber) | Base-10 logarithm of a complex number
IMLOG2(inumber) | Base-2 logarithm of a complex number
IMPOWER(inumber, number) | A complex number raised to a power
IMPRODUCT(inumber1, [inumber2], ...) | Product of complex numbers
IMREAL(inumber) | Real coefficient of a complex number
IMSEC(inumber) | Secant of a complex number
IMSECH(inumber) | Hyperbolic secant of a complex number
IMSIN(inumber) | Sine of a complex number
IMSINH(inumber) | Hyperbolic sine of a complex number
IMSQRT(inumber) | Square root of a complex number
IMSUB(inumber1, inumber2) | Difference of two complex numbers
IMSUM(inumber1, [inumber2], ...) | Sum of complex numbers
IMTAN(inumber) | Tangent of a complex number
OCT2BIN(number, [places]) | Converts octal to binary
OCT2DEC(number) | Converts octal to decimal
OCT2HEX(number, [places]) | Converts octal to hexadecimal

AMORDEGRC(cost, date_purchased, first_period, salvage, period, rate, [basis]) | Depreciation for a period, French system with coefficients
AMORLINC(cost, date_purchased, first_period, salvage, period, rate, [basis]) | Depreciation for a period, French linear system
CUMIPMT(rate, nper, pv, start_period, end_period, type) | Cumulative interest paid between two periods
CUMPRINC(rate, nper, pv, start_period, end_period, type) | Cumulative principal paid between two periods
DB(cost, salvage, life, period, [month]) | Depreciation for a period, fixed-declining balance
DDB(cost, salvage, life, period, [factor]) | Depreciation for a period, double-declining balance
DOLLARDE(fractional_dollar, fraction) | Converts a fractional dollar price to a decimal
DOLLARFR(decimal_dollar, fraction) | Converts a decimal dollar price to a fraction
EFFECT(nominal_rate, npery) | Effective annual interest rate
FV(rate, nper, pmt, [pv], [type]) | Future value of an investment
FVSCHEDULE(principal, schedule) | Future value of a principal after a series of interest rates
IPMT(rate, per, nper, pv, [fv], [type]) | Interest paid in a period
IRR(values, [guess]) | Internal rate of return of a series of cash flows
ISPMT(rate, per, nper, pv) | Interest paid in a period, with even principal payments
MIRR(values, finance_rate, reinvest_rate) | Modified internal rate of return
NOMINAL(effect_rate, npery) | Nominal annual interest rate
NPER(rate, pmt, pv, [fv], [type]) | Number of periods of an investment
NPV(rate, value1, [value2], ...) | Net present value of periodic cash flows
PDURATION(rate, pv, fv) | Number of periods for an investment to reach a value
PMT(rate, nper, pv, [fv], [type]) | Payment per period of a loan
PPMT(rate, per, nper, pv, [fv], [type]) | Principal paid in a period
PV(rate, nper, pmt, [fv], [type]) | Present value of an investment
RATE(nper, pmt, pv, [fv], [type], [guess]) | Interest rate per period
RRI(nper, pv, fv) | Equivalent interest rate for the growth of an investment
SLN(cost, salvage, life) | Straight-line depreciation for one period
SYD(cost, salvage, life, per) | Sum-of-years' digits depreciation for a period
VDB(cost, salvage, life, start_period, end_period, [factor], [no_switch]) | Depreciation for any period, declining balance
XIRR(values, dates, [guess]) | Internal rate of return of cash flows on given dates
XNPV(rate, values, dates) | Net present value of cash flows on given dates

ADDRESS(row_num, column_num, [abs_num], [a1], [sheet_text]) | A cell address as text
AREAS(reference) | Number of areas in a reference
CHOOSECOLS(array, col_num1, [col_num2], ...) | The given columns of an array
CHOOSEROWS(array, row_num1, [row_num2], ...) | The given rows of an array
COLUMN([reference]) | Column number of a reference
COLUMNS(array) | Number of columns in a reference or array
DROP(array, rows, [columns]) | An array without some rows or columns at the start or end
EXPAND(array, rows, [columns], [pad_with]) | An array grown to the given size
FILTER(array, include, [if_empty]) | The rows (or columns) of an array that meet a condition
FORMULATEXT(reference) | The formula of a cell as text
HLOOKUP(lookup_value, table_array, row_index_num, [range_lookup]) | Looks up a value in the top row and returns a value in the same column
HSTACK(array1, [array2], ...) | Joins arrays side by side
HYPERLINK(link_location, [friendly_name]) | A link to a document or web page
INDEX(array, row_num, [column_num], [area_num]) | The value at a row and column of a range or array
INDIRECT(ref_text, [a1]) | The reference given by a text string
LOOKUP(lookup_value, lookup_vector, [result_vector]) | Looks up a value in a row or column
MATCH(lookup_value, lookup_array, [match_type]) | Position of a value in a row or column
OFFSET(reference, rows, cols, [height], [width]) | A reference offset from a given reference
ROW([reference]) | Row number of a reference
ROWS(array) | Number of rows in a reference or array
SEQUENCE(rows, [columns], [start], [step]) | An array of sequential numbers
SORT(array, [sort_index], [sort_order], [by_col]) | Sorts the contents of a range or array
SORTBY(array, by_array1, [sort_order1], [by_array2, sort_order2], ...) | Sorts a range or array by the values in other ranges
TAKE(array, rows, [columns]) | The first or last rows or columns of an array
TOCOL(array, [ignore], [scan_by_column]) | An array as a single column
TOROW(array, [ignore], [scan_by_column]) | An array as a single row
TRANSPOSE(array) | Swaps the rows and columns of an array
TRIMRANGE(range, [trim_rows], [trim_cols]) | A range without its empty outer rows and columns
UNIQUE(array, [by_col], [exactly_once]) | The unique values in a range or array
VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup]) | Looks up a value in the first column and returns a value in the same row
VSTACK(array1, [array2], ...) | Stacks arrays on top of each other
WRAPCOLS(vector, wrap_count, [pad_with]) | Wraps a row or column into columns
WRAPROWS(vector, wrap_count, [pad_with]) | Wraps a row or column into rows
XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode]) | Looks up a value and returns the matching item from another range
XMATCH(lookup_value, lookup_array, [match_mode], [search_mode]) | Position of a value in a row, column or array

GROUPBY(row_fields, values, function, [field_headers], [total_depth], [sort_order], [filter_array], [field_relationship]) | Groups and aggregates values by row fields
PIVOTBY(row_fields, col_fields, values, function, [field_headers], [row_total_depth], [row_sort_order], [col_total_depth], [col_sort_order], [filter_array], [relative_to]) | Groups and aggregates values by row and column fields

BYCOL(array, lambda) | Applies a LAMBDA to each column
BYROW(array, lambda) | Applies a LAMBDA to each row
ISOMITTED(argument) | TRUE if a LAMBDA argument was left out
LAMBDA([parameter1], ..., calculation) | A reusable function with parameters
LET(name1, name_value1, calculation_or_name2, [name_value2, calculation_or_name3], ...) | Names intermediate results for use in a calculation
MAKEARRAY(rows, cols, lambda) | An array of a given size built by a LAMBDA
MAP(array1, [array2], ..., lambda) | Applies a LAMBDA to each value of one or more arrays
REDUCE(initial_value, array, lambda) | Reduces an array to one value with a LAMBDA accumulator
SCAN(initial_value, array, lambda) | Every intermediate value of a LAMBDA accumulator over an array

AND(logical1, [logical2], ...) | TRUE if all its arguments are TRUE
CHOOSE(index_num, value1, [value2], ...) | Picks a value from a list by position
ERROR.TYPE(error_val) | The number of an error value
FALSE() | The logical value FALSE
IF(logical_test, [value_if_true], [value_if_false]) | One value if a condition is TRUE, another if it's FALSE
IFERROR(value, value_if_error) | A value, or another if the first is an error
IFNA(value, value_if_na) | A value, or another if the first is #N/A
IFS(logical_test1, value_if_true1, [logical_test2, value_if_true2], ...) | The value for the first condition that is TRUE
ISBLANK(value) | TRUE if the value is empty
ISERR(value) | TRUE if the value is an error other than #N/A
ISERROR(value) | TRUE if the value is any error
ISEVEN(number) | TRUE if the number is even
ISFORMULA(reference) | TRUE if the cell contains a formula
ISLOGICAL(value) | TRUE if the value is TRUE or FALSE
ISNA(value) | TRUE if the value is #N/A
ISNONTEXT(value) | TRUE if the value isn't text
ISNUMBER(value) | TRUE if the value is a number
ISODD(number) | TRUE if the number is odd
ISREF(value) | TRUE if the value is a reference
ISTEXT(value) | TRUE if the value is text
N(value) | A value converted to a number
NA() | The error value #N/A
NOT(logical) | Reverses TRUE and FALSE
OR(logical1, [logical2], ...) | TRUE if any argument is TRUE
SWITCH(expression, value1, result1, [default_or_value2, result2], ...) | The result for the first value that matches the expression
T(value) | The value if it's text, otherwise empty text
TRUE() | The logical value TRUE
TYPE(value) | The type of a value: 1 number, 2 text, 4 logical, 16 error, 64 array
XOR(logical1, [logical2], ...) | TRUE if an odd number of arguments are TRUE

GROWTH(known_y's, [known_x's], [new_x's], [const]) | Values along an exponential trend
LINEST(known_y's, [known_x's], [const], [stats]) | Statistics of a linear trend (least squares)
LOGEST(known_y's, [known_x's], [const], [stats]) | Statistics of an exponential curve fit
TREND(known_y's, [known_x's], [new_x's], [const]) | Values along a linear trend

CHAR(number) | The character with a given code
CLEAN(text) | Removes non-printable characters from text
CODE(text) | Code of the first character of text
CONCAT(text1, [text2], ...) | Joins text and ranges
CONCATENATE(text1, [text2], ...) | Joins text items
DOLLAR(number, [decimals]) | A number as text in currency format
EXACT(text1, text2) | TRUE if two texts are exactly the same (case-sensitive)
FIND(find_text, within_text, [start_num]) | Position of one text in another (case-sensitive)
FIXED(number, [decimals], [no_commas]) | A number as text with a fixed number of decimals
LEFT(text, [num_chars]) | The first characters of text
LEN(text) | Number of characters in text
LOWER(text) | Text in lower case
MID(text, start_num, num_chars) | Characters from the middle of text
NUMBERVALUE(text, [decimal_separator], [group_separator]) | Converts text to a number, with given separators
PROPER(text) | Capitalizes the first letter of each word
REPLACE(old_text, start_num, num_chars, new_text) | Replaces characters at a position in text
REPT(text, number_times) | Repeats text a number of times
RIGHT(text, [num_chars]) | The last characters of text
SEARCH(find_text, within_text, [start_num]) | Position of one text in another (not case-sensitive, wildcards)
SUBSTITUTE(text, old_text, new_text, [instance_num]) | Replaces occurrences of one text with another
TEXT(value, format_text) | Formats a number as text
TEXTAFTER(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found]) | The text after a delimiter
TEXTBEFORE(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found]) | The text before a delimiter
TEXTJOIN(delimiter, ignore_empty, text1, [text2], ...) | Joins text with a delimiter
TRIM(text) | Removes extra spaces from text
UNICHAR(number) | The Unicode character with a given code
UNICODE(text) | Unicode code of the first character of text
UPPER(text) | Text in upper case
VALUE(text) | Converts text to a number
"""

SIGNATURES: dict[str, Sig] = {}
for _line in _DATA.splitlines():
    if _line.strip():
        _sig = _parse_line(_line)
        SIGNATURES[_sig.name] = _sig
