# -*- coding: utf-8 -*-
"""Excel 兼容函数库。

约定：
- 区域参数为二维列表（行×列）；聚合函数用 numeric_args 展平（忽略文本/逻辑）。
- 错误值以抛出 ExcelError 传播；引擎捕获后作为单元格结果。
- 日期以 Excel 序列号（1899-12-30 起）表示。
- ctx 提供 now()/today()/resolve_name()/cell_value() 等运行时能力。
"""
from __future__ import annotations

import math
import random
import re
import statistics
from datetime import datetime, timedelta
from pathlib import Path

from .errors import (ExcelError, err, is_error, to_number, to_text, to_bool,
                     truthy, compare_values, values_equal, flatten, numeric_args)
from .parser import col_to_num, num_to_col, parse_a1

FUNCS = {}
VOLATILE = set()


def register(name, volatile=False):
    def deco(fn):
        FUNCS[name.upper()] = fn
        if volatile:
            VOLATILE.add(name.upper())
        return fn
    return deco


def _num(v):
    n = to_number(v)
    if is_error(n):
        raise n
    return n


def _first_num(args):
    vals = flatten(args)
    if not vals:
        raise err("VALUE")
    return _num(vals[0])


def _grid(v):
    """把参数规范为二维列表。"""
    if isinstance(v, list):
        if v and isinstance(v[0], list):
            return v
        return [v]
    return [[v]]


def _criteria_match(value, criterion):
    """COUNTIF/SUMIF 条件匹配：支持 >10、<>x、文本通配符 * ?。"""
    if is_error(criterion):
        raise criterion
    if isinstance(criterion, (int, float)) and not isinstance(criterion, bool):
        return values_equal(value, criterion)
    s = to_text(criterion)
    m = re.match(r"^(>=|<=|<>|>|<|=)(.*)$", s)
    if m:
        op, rest = m.group(1), m.group(2)
        rn = to_number(rest)
        if not is_error(rn) and isinstance(value, (int, float, type(None))):
            vn = _num(value) if value not in (None, "") else 0
            if op == ">":
                return vn > rn
            if op == "<":
                return vn < rn
            if op == ">=":
                return vn >= rn
            if op == "<=":
                return vn <= rn
            if op == "=":
                return vn == rn
            if op == "<>":
                return vn != rn
        cmp = compare_values(value if value is not None else "", rest)
        if op == ">":
            return cmp > 0
        if op == "<":
            return cmp < 0
        if op == ">=":
            return cmp >= 0
        if op == "<=":
            return cmp <= 0
        if op == "=":
            return cmp == 0
        if op == "<>":
            return cmp != 0
    # 通配符文本匹配
    if isinstance(value, str) or value is None:
        pattern = re.escape(s).replace(r"\*", ".*").replace(r"\?", ".")
        return re.fullmatch(pattern, to_text(value), re.IGNORECASE) is not None
    return values_equal(value, criterion)


# ================================================================ 数学
@register("SUM")
def f_sum(*args):
    return sum(numeric_args(args))


@register("SUMIF")
def f_sumif(range_, criteria, sum_range=None):
    rng = _grid(range_)
    target = _grid(sum_range) if sum_range is not None else rng
    total = 0
    for i, row in enumerate(rng):
        for j, v in enumerate(row):
            if _criteria_match(v, criteria):
                tv = target[i][j] if i < len(target) and j < len(target[i]) else None
                if isinstance(tv, (int, float)) and not isinstance(tv, bool):
                    total += tv
    return total


@register("SUMIFS")
def f_sumifs(sum_range, *pairs):
    if len(pairs) % 2 != 0:
        raise err("VALUE")
    target = _grid(sum_range)
    conds = [(_grid(pairs[k]), pairs[k + 1]) for k in range(0, len(pairs), 2)]
    total = 0
    for i, row in enumerate(target):
        for j, v in enumerate(row):
            ok = True
            for rng, crit in conds:
                cv = rng[i][j] if i < len(rng) and j < len(rng[i]) else None
                if not _criteria_match(cv, crit):
                    ok = False
                    break
            if ok and isinstance(v, (int, float)) and not isinstance(v, bool):
                total += v
    return total


@register("PRODUCT")
def f_product(*args):
    nums = numeric_args(args)
    if not nums:
        return 0
    r = 1
    for n in nums:
        r *= n
    return r


@register("ABS")
def f_abs(x):
    return abs(_num(x))


@register("SIGN")
def f_sign(x):
    n = _num(x)
    return (n > 0) - (n < 0)


@register("INT")
def f_int(x):
    return math.floor(_num(x))


@register("TRUNC")
def f_trunc(x, digits=0):
    n, d = _num(x), int(_num(digits))
    f = 10 ** d
    return math.trunc(n * f) / f


@register("ROUND")
def f_round(x, digits=0):
    n, d = _num(x), int(_num(digits))
    f = 10 ** d
    v = n * f
    return math.floor(v + 0.5) / f if v >= 0 else math.ceil(v - 0.5) / f


@register("ROUNDUP")
def f_roundup(x, digits=0):
    n, d = _num(x), int(_num(digits))
    f = 10 ** d
    v = n * f
    return math.ceil(v) / f if v >= 0 else math.floor(v) / f


@register("ROUNDDOWN")
def f_rounddown(x, digits=0):
    n, d = _num(x), int(_num(digits))
    f = 10 ** d
    v = n * f
    return math.floor(v) / f if v >= 0 else math.ceil(v) / f


@register("MROUND")
def f_mround(x, multiple):
    n, m = _num(x), _num(multiple)
    if m == 0:
        return 0
    if (n < 0) != (m < 0):
        raise err("NUM")
    return round(n / m) * m


@register("CEILING")
def f_ceiling(x, significance=1):
    n, s = _num(x), _num(significance)
    if s == 0:
        return 0
    return math.ceil(n / s) * s


@register("FLOOR")
def f_floor(x, significance=1):
    n, s = _num(x), _num(significance)
    if s == 0:
        raise err("DIV")
    return math.floor(n / s) * s


@register("MOD")
def f_mod(a, b):
    x, y = _num(a), _num(b)
    if y == 0:
        raise err("DIV")
    return x - y * math.floor(x / y)


@register("QUOTIENT")
def f_quotient(a, b):
    x, y = _num(a), _num(b)
    if y == 0:
        raise err("DIV")
    return int(x / y)


@register("POWER")
def f_power(a, b):
    r = _num(a) ** _num(b)
    if isinstance(r, complex):
        raise err("NUM")
    return r


@register("SQRT")
def f_sqrt(x):
    n = _num(x)
    if n < 0:
        raise err("NUM")
    return math.sqrt(n)


@register("SQRTPI")
def f_sqrtpi(x):
    n = _num(x)
    if n < 0:
        raise err("NUM")
    return math.sqrt(n * math.pi)


@register("EXP")
def f_exp(x):
    return math.exp(_num(x))


@register("LN")
def f_ln(x):
    n = _num(x)
    if n <= 0:
        raise err("NUM")
    return math.log(n)


@register("LOG")
def f_log(x, base=10):
    n, b = _num(x), _num(base)
    if n <= 0 or b <= 0 or b == 1:
        raise err("NUM")
    return math.log(n, b)


@register("LOG10")
def f_log10(x):
    n = _num(x)
    if n <= 0:
        raise err("NUM")
    return math.log10(n)


@register("PI")
def f_pi():
    return math.pi


@register("SIN")
def f_sin(x):
    return math.sin(_num(x))


@register("COS")
def f_cos(x):
    return math.cos(_num(x))


@register("TAN")
def f_tan(x):
    return math.tan(_num(x))


@register("ASIN")
def f_asin(x):
    n = _num(x)
    if not -1 <= n <= 1:
        raise err("NUM")
    return math.asin(n)


@register("ACOS")
def f_acos(x):
    n = _num(x)
    if not -1 <= n <= 1:
        raise err("NUM")
    return math.acos(n)


@register("ATAN")
def f_atan(x):
    return math.atan(_num(x))


@register("ATAN2")
def f_atan2(x, y):
    a, b = _num(x), _num(y)
    if a == 0 and b == 0:
        raise err("DIV")
    return math.atan2(b, a)


@register("SINH")
def f_sinh(x):
    return math.sinh(_num(x))


@register("COSH")
def f_cosh(x):
    return math.cosh(_num(x))


@register("TANH")
def f_tanh(x):
    return math.tanh(_num(x))


@register("DEGREES")
def f_degrees(x):
    return math.degrees(_num(x))


@register("RADIANS")
def f_radians(x):
    return math.radians(_num(x))


@register("FACT")
def f_fact(x):
    n = int(_num(x))
    if n < 0:
        raise err("NUM")
    return math.factorial(n)


@register("FACTDOUBLE")
def f_factdouble(x):
    n = int(_num(x))
    if n < 0:
        raise err("NUM")
    r = 1
    while n > 1:
        r *= n
        n -= 2
    return r


@register("COMBIN")
def f_combin(n, k):
    a, b = int(_num(n)), int(_num(k))
    if a < 0 or b < 0 or b > a:
        raise err("NUM")
    return math.comb(a, b)


@register("PERMUT")
def f_permut(n, k):
    a, b = int(_num(n)), int(_num(k))
    if a < 0 or b < 0 or b > a:
        raise err("NUM")
    return math.perm(a, b)


@register("GCD")
def f_gcd(*args):
    nums = [int(n) for n in numeric_args(args)]
    if any(n < 0 for n in nums):
        raise err("NUM")
    return math.gcd(*nums) if nums else 0


@register("LCM")
def f_lcm(*args):
    nums = [int(n) for n in numeric_args(args)]
    if any(n < 0 for n in nums):
        raise err("NUM")
    return math.lcm(*nums) if nums else 0


@register("RAND", volatile=True)
def f_rand():
    return random.random()


@register("RANDBETWEEN", volatile=True)
def f_randbetween(lo, hi):
    a, b = int(_num(lo)), int(_num(hi))
    if a > b:
        raise err("NUM")
    return random.randint(a, b)


@register("ROMAN")
def f_roman(x, form=0):
    n = int(_num(x))
    if not 0 < n < 4000:
        raise err("VALUE")
    vals = [1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1]
    syms = ["M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I"]
    out = ""
    for v, s in zip(vals, syms):
        while n >= v:
            out += s
            n -= v
    return out


@register("ARABIC")
def f_arabic(s):
    roman = {"I": 1, "V": 5, "X": 10, "L": 50, "C": 100, "D": 500, "M": 1000}
    txt = to_text(s).upper()
    total, prev = 0, 0
    for ch in reversed(txt):
        if ch not in roman:
            raise err("VALUE")
        v = roman[ch]
        total += -v if v < prev else v
        prev = max(prev, v)
    return total


@register("SUMPRODUCT")
def f_sumproduct(*arrays):
    grids = [_grid(a) for a in arrays]
    rows = max(len(g) for g in grids)
    cols = max(len(g[0]) for g in grids)
    total = 0
    for i in range(rows):
        for j in range(cols):
            p = 1
            for g in grids:
                v = g[i][j] if i < len(g) and j < len(g[i]) else 0
                n = to_number(v)
                p *= 0 if is_error(n) else n
            total += p
    return total


@register("SUMSQ")
def f_sumsq(*args):
    return sum(n * n for n in numeric_args(args))


@register("SERIESSUM")
def f_seriessum(x, n, m, coeffs):
    xv, nv, mv = _num(x), _num(n), _num(m)
    total = 0
    for i, c in enumerate(flatten([coeffs])):
        total += _num(c) * xv ** (nv + i * mv)
    return total


# ================================================================ 统计
@register("AVERAGE")
def f_average(*args):
    nums = numeric_args(args)
    if not nums:
        raise err("DIV")
    return sum(nums) / len(nums)


@register("AVERAGEA")
def f_averagea(*args):
    vals = []
    for v in flatten(args):
        if is_error(v):
            raise v
        if isinstance(v, bool):
            vals.append(1 if v else 0)
        elif isinstance(v, (int, float)):
            vals.append(v)
        elif isinstance(v, str) and v != "":
            vals.append(0)
    if not vals:
        raise err("DIV")
    return sum(vals) / len(vals)


@register("AVERAGEIF")
def f_averageif(range_, criteria, average_range=None):
    rng = _grid(range_)
    target = _grid(average_range) if average_range is not None else rng
    vals = []
    for i, row in enumerate(rng):
        for j, v in enumerate(row):
            if _criteria_match(v, criteria):
                tv = target[i][j] if i < len(target) and j < len(target[i]) else None
                if isinstance(tv, (int, float)) and not isinstance(tv, bool):
                    vals.append(tv)
    if not vals:
        raise err("DIV")
    return sum(vals) / len(vals)


@register("AVERAGEIFS")
def f_averageifs(avg_range, *pairs):
    target = _grid(avg_range)
    conds = [(_grid(pairs[k]), pairs[k + 1]) for k in range(0, len(pairs), 2)]
    vals = []
    for i, row in enumerate(target):
        for j, v in enumerate(row):
            ok = all(_criteria_match(rng[i][j] if i < len(rng) and j < len(rng[i]) else None, crit)
                     for rng, crit in conds)
            if ok and isinstance(v, (int, float)) and not isinstance(v, bool):
                vals.append(v)
    if not vals:
        raise err("DIV")
    return sum(vals) / len(vals)


@register("MEDIAN")
def f_median(*args):
    nums = numeric_args(args)
    if not nums:
        raise err("NUM")
    return statistics.median(nums)


@register("MODE")
def f_mode(*args):
    nums = numeric_args(args)
    if not nums:
        raise err("NA")
    try:
        return statistics.mode(nums)
    except statistics.StatisticsError:
        raise err("NA")


@register("MODE.SNGL")
def f_modesngl(*args):
    return f_mode(*args)


@register("STDEV")
def f_stdev(*args):
    nums = numeric_args(args)
    if len(nums) < 2:
        raise err("DIV")
    return statistics.stdev(nums)


@register("STDEV.S")
def f_stdevs(*args):
    return f_stdev(*args)


@register("STDEVP")
def f_stdevp(*args):
    nums = numeric_args(args)
    if not nums:
        raise err("DIV")
    return statistics.pstdev(nums)


@register("STDEV.P")
def f_stdevp2(*args):
    return f_stdevp(*args)


@register("VAR")
def f_var(*args):
    nums = numeric_args(args)
    if len(nums) < 2:
        raise err("DIV")
    return statistics.variance(nums)


@register("VAR.S")
def f_vars(*args):
    return f_var(*args)


@register("VARP")
def f_varp(*args):
    nums = numeric_args(args)
    if not nums:
        raise err("DIV")
    return statistics.pvariance(nums)


@register("VAR.P")
def f_varp2(*args):
    return f_varp(*args)


@register("MIN")
def f_min(*args):
    nums = numeric_args(args)
    return min(nums) if nums else 0


@register("MAX")
def f_max(*args):
    nums = numeric_args(args)
    return max(nums) if nums else 0


@register("MINA")
def f_mina(*args):
    vals = [1 if v is True else 0 if v is False else v
            for v in flatten(args) if isinstance(v, (int, float, bool))]
    return min(vals) if vals else 0


@register("MAXA")
def f_maxa(*args):
    vals = [1 if v is True else 0 if v is False else v
            for v in flatten(args) if isinstance(v, (int, float, bool))]
    return max(vals) if vals else 0


@register("LARGE")
def f_large(array, k):
    nums = numeric_args([array])
    kk = int(_num(k))
    if kk < 1 or kk > len(nums):
        raise err("NUM")
    return sorted(nums, reverse=True)[kk - 1]


@register("SMALL")
def f_small(array, k):
    nums = numeric_args([array])
    kk = int(_num(k))
    if kk < 1 or kk > len(nums):
        raise err("NUM")
    return sorted(nums)[kk - 1]


@register("COUNT")
def f_count(*args):
    return len(numeric_args(args))


@register("COUNTA")
def f_counta(*args):
    return sum(1 for v in flatten(args) if v is not None and v != "")


@register("COUNTBLANK")
def f_countblank(range_):
    return sum(1 for v in flatten([range_]) if v is None or v == "")


@register("COUNTIF")
def f_countif(range_, criteria):
    return sum(1 for v in flatten([range_]) if _criteria_match(v, criteria))


@register("COUNTIFS")
def f_countifs(*pairs):
    if len(pairs) % 2 != 0:
        raise err("VALUE")
    grids = [(_grid(pairs[k]), pairs[k + 1]) for k in range(0, len(pairs), 2)]
    rows = max(len(g) for g, _ in grids)
    cols = max(len(g[0]) for g, _ in grids)
    total = 0
    for i in range(rows):
        for j in range(cols):
            if all(_criteria_match(g[i][j] if i < len(g) and j < len(g[i]) else None, crit)
                   for g, crit in grids):
                total += 1
    return total


@register("RANK")
def f_rank(x, ref, order=0):
    n = _num(x)
    nums = numeric_args([ref])
    asc = truthy(order)
    sorted_nums = sorted(nums, reverse=not asc)
    if n not in nums:
        raise err("NA")
    return sorted_nums.index(n) + 1


@register("RANK.EQ")
def f_rankeq(x, ref, order=0):
    return f_rank(x, ref, order)


@register("PERCENTILE")
def f_percentile(array, k):
    nums = sorted(numeric_args([array]))
    kv = _num(k)
    if not nums or not 0 <= kv <= 1:
        raise err("NUM")
    pos = kv * (len(nums) - 1)
    lo = int(math.floor(pos))
    hi = int(math.ceil(pos))
    if lo == hi:
        return nums[lo]
    return nums[lo] + (nums[hi] - nums[lo]) * (pos - lo)


@register("PERCENTILE.INC")
def f_percentileinc(array, k):
    return f_percentile(array, k)


@register("QUARTILE")
def f_quartile(array, quart):
    return f_percentile(array, _num(quart) / 4)


@register("QUARTILE.INC")
def f_quartileinc(array, quart):
    return f_quartile(array, quart)


@register("PERCENTRANK")
def f_percentrank(array, x, significance=3):
    nums = sorted(numeric_args([array]))
    xv = _num(x)
    if xv < nums[0] or xv > nums[-1]:
        raise err("NA")
    below = sum(1 for n in nums if n < xv)
    rank = below / (len(nums) - 1) if len(nums) > 1 else 0
    s = int(_num(significance))
    return math.trunc(rank * 10 ** s) / 10 ** s


@register("CORREL")
def f_correl(a1, a2):
    x, y = numeric_args([a1]), numeric_args([a2])
    if len(x) != len(y) or len(x) < 2:
        raise err("NA")
    try:
        return statistics.correlation(x, y)
    except statistics.StatisticsError:
        raise err("DIV")


@register("PEARSON")
def f_pearson(a1, a2):
    return f_correl(a1, a2)


@register("SLOPE")
def f_slope(ys, xs):
    y, x = numeric_args([ys]), numeric_args([xs])
    if len(x) != len(y) or len(x) < 2:
        raise err("NA")
    mx, my = sum(x) / len(x), sum(y) / len(y)
    den = sum((xi - mx) ** 2 for xi in x)
    if den == 0:
        raise err("DIV")
    return sum((xi - mx) * (yi - my) for xi, yi in zip(x, y)) / den


@register("INTERCEPT")
def f_intercept(ys, xs):
    y, x = numeric_args([ys]), numeric_args([xs])
    slope = f_slope(ys, xs)
    return sum(y) / len(y) - slope * sum(x) / len(x)


@register("FORECAST")
def f_forecast(x, ys, xs):
    xv = _num(x)
    return f_intercept(ys, xs) + f_slope(ys, xs) * xv


@register("FORECAST.LINEAR")
def f_forecastlinear(x, ys, xs):
    return f_forecast(x, ys, xs)


@register("RSQ")
def f_rsq(ys, xs):
    r = f_correl(ys, xs)
    return r * r


@register("COVARIANCE.S")
def f_covs(a1, a2):
    x, y = numeric_args([a1]), numeric_args([a2])
    if len(x) != len(y) or len(x) < 2:
        raise err("NA")
    return statistics.covariance(x, y)


@register("COVARIANCE.P")
def f_covp(a1, a2):
    x, y = numeric_args([a1]), numeric_args([a2])
    if len(x) != len(y) or not x:
        raise err("NA")
    mx, my = sum(x) / len(x), sum(y) / len(y)
    return sum((xi - mx) * (yi - my) for xi, yi in zip(x, y)) / len(x)


@register("GEOMEAN")
def f_geomean(*args):
    nums = numeric_args(args)
    if not nums or any(n <= 0 for n in nums):
        raise err("NUM")
    return math.exp(sum(math.log(n) for n in nums) / len(nums))


@register("HARMEAN")
def f_harmean(*args):
    nums = numeric_args(args)
    if not nums or any(n <= 0 for n in nums):
        raise err("NUM")
    return len(nums) / sum(1 / n for n in nums)


@register("AVEDEV")
def f_avedev(*args):
    nums = numeric_args(args)
    if not nums:
        raise err("NUM")
    m = sum(nums) / len(nums)
    return sum(abs(n - m) for n in nums) / len(nums)


@register("DEVSQ")
def f_devsq(*args):
    nums = numeric_args(args)
    m = sum(nums) / len(nums) if nums else 0
    return sum((n - m) ** 2 for n in nums)


@register("SKEW")
def f_skew(*args):
    nums = numeric_args(args)
    n = len(nums)
    if n < 3:
        raise err("DIV")
    m = sum(nums) / n
    s = statistics.stdev(nums)
    if s == 0:
        raise err("DIV")
    return n / ((n - 1) * (n - 2)) * sum(((x - m) / s) ** 3 for x in nums)


@register("KURT")
def f_kurt(*args):
    nums = numeric_args(args)
    n = len(nums)
    if n < 4:
        raise err("DIV")
    m = sum(nums) / n
    s = statistics.stdev(nums)
    if s == 0:
        raise err("DIV")
    t = sum(((x - m) / s) ** 4 for x in nums)
    return n * (n + 1) / ((n - 1) * (n - 2) * (n - 3)) * t - 3 * (n - 1) ** 2 / ((n - 2) * (n - 3))


# ================================================================ 逻辑
@register("IF")
def f_if(cond, then=True, else_=False):
    return then if truthy(cond) else else_


@register("IFS")
def f_ifs(*pairs):
    for k in range(0, len(pairs) - 1, 2):
        if truthy(pairs[k]):
            return pairs[k + 1]
    raise err("NA")


@register("AND")
def f_and(*args):
    vals = flatten(args)
    result = True
    seen = False
    for v in vals:
        if is_error(v):
            raise v
        if isinstance(v, (bool, int, float)):
            seen = True
            result = result and truthy(v)
    if not seen:
        raise err("VALUE")
    return result


@register("OR")
def f_or(*args):
    vals = flatten(args)
    result = False
    seen = False
    for v in vals:
        if is_error(v):
            raise v
        if isinstance(v, (bool, int, float)):
            seen = True
            result = result or truthy(v)
    if not seen:
        raise err("VALUE")
    return result


@register("NOT")
def f_not(x):
    return not truthy(x)


@register("XOR")
def f_xor(*args):
    vals = [truthy(v) for v in flatten(args) if isinstance(v, (bool, int, float))]
    return sum(vals) % 2 == 1


@register("TRUE")
def f_true():
    return True


@register("FALSE")
def f_false():
    return False


@register("IFERROR")
def f_iferror(value, fallback):
    return fallback if is_error(value) else value


@register("IFNA")
def f_ifna(value, fallback):
    return fallback if is_error(value) and value.code == "#N/A" else value


@register("SWITCH")
def f_switch(expr, *args):
    i = 0
    while i + 1 < len(args):
        if values_equal(expr, args[i]):
            return args[i + 1]
        i += 2
    if i < len(args):
        return args[i]
    raise err("NA")


@register("CHOOSE")
def f_choose(index, *values):
    k = int(_num(index))
    if k < 1 or k > len(values):
        raise err("VALUE")
    return values[k - 1]


# ================================================================ 文本
@register("CONCATENATE")
def f_concatenate(*args):
    return "".join(to_text(v) for v in flatten(args))


@register("CONCAT")
def f_concat(*args):
    return "".join(to_text(v) for v in flatten(args))


@register("TEXTJOIN")
def f_textjoin(delimiter, ignore_empty, *args):
    delim = to_text(delimiter)
    skip = truthy(ignore_empty)
    parts = [to_text(v) for v in flatten(args)]
    if skip:
        parts = [p for p in parts if p != ""]
    return delim.join(parts)


@register("LEFT")
def f_left(text, n=1):
    return to_text(text)[:int(_num(n))]


@register("RIGHT")
def f_right(text, n=1):
    k = int(_num(n))
    s = to_text(text)
    return s[-k:] if k > 0 else ""


@register("MID")
def f_mid(text, start, n):
    s = to_text(text)
    a, b = int(_num(start)), int(_num(n))
    if a < 1 or b < 0:
        raise err("VALUE")
    return s[a - 1:a - 1 + b]


@register("LEN")
def f_len(text):
    return len(to_text(text))


@register("LOWER")
def f_lower(text):
    return to_text(text).lower()


@register("UPPER")
def f_upper(text):
    return to_text(text).upper()


@register("PROPER")
def f_proper(text):
    return re.sub(r"[A-Za-z]+", lambda m: m.group(0).capitalize(), to_text(text))


@register("TRIM")
def f_trim(text):
    return re.sub(r" +", " ", to_text(text)).strip()


@register("CLEAN")
def f_clean(text):
    return re.sub(r"[\x00-\x1f]", "", to_text(text))


@register("REPT")
def f_rept(text, n):
    k = int(_num(n))
    if k < 0:
        raise err("VALUE")
    return to_text(text) * k


@register("SUBSTITUTE")
def f_substitute(text, old, new, instance=None):
    s, o, nw = to_text(text), to_text(old), to_text(new)
    if instance is None:
        return s.replace(o, nw)
    k = int(_num(instance))
    if k < 1:
        raise err("VALUE")
    idx, count = -1, 0
    while count < k:
        idx = s.find(o, idx + 1)
        if idx == -1:
            return s
        count += 1
    return s[:idx] + nw + s[idx + len(o):]


@register("REPLACE")
def f_replace(old_text, start, num_chars, new_text):
    s = to_text(old_text)
    a, b = int(_num(start)), int(_num(num_chars))
    if a < 1 or b < 0:
        raise err("VALUE")
    return s[:a - 1] + to_text(new_text) + s[a - 1 + b:]


@register("FIND")
def f_find(find_text, within, start=1):
    s, f = to_text(within), to_text(find_text)
    a = int(_num(start))
    idx = s.find(f, a - 1)
    if idx == -1:
        raise err("VALUE")
    return idx + 1


@register("SEARCH")
def f_search(find_text, within, start=1):
    s, f = to_text(within).casefold(), to_text(find_text).casefold()
    a = int(_num(start))
    pattern = re.escape(f).replace(r"\*", ".*").replace(r"\?", ".")
    m = re.search(pattern, s[a - 1:])
    if not m:
        raise err("VALUE")
    return m.start() + a


@register("EXACT")
def f_exact(a, b):
    return to_text(a) == to_text(b)


@register("TEXT")
def f_text(value, fmt):
    from ..numfmt import format_value
    return format_value(value, to_text(fmt))


@register("VALUE")
def f_value(text):
    return _num(to_text(text))


@register("N")
def f_n(value):
    if isinstance(value, bool):
        return 1 if value else 0
    if isinstance(value, (int, float)):
        return value
    return 0


@register("T")
def f_t(value):
    return value if isinstance(value, str) else ""


@register("CHAR")
def f_char(code):
    k = int(_num(code))
    if not 1 <= k <= 255:
        raise err("VALUE")
    return chr(k)


@register("UNICHAR")
def f_unichar(code):
    k = int(_num(code))
    if k < 1:
        raise err("VALUE")
    return chr(k)


@register("CODE")
def f_code(text):
    s = to_text(text)
    if not s:
        raise err("VALUE")
    return ord(s[0])


@register("UNICODE")
def f_unicode(text):
    return f_code(text)


@register("DOLLAR")
def f_dollar(x, decimals=2):
    n, d = _num(x), int(_num(decimals))
    return ("-" if n < 0 else "") + "$" + f"{abs(round(n, d)):,.{max(0, d)}f}"


@register("FIXED")
def f_fixed(x, decimals=2, no_commas=False):
    n, d = _num(x), int(_num(decimals))
    s = f"{abs(round(n, d)):,.{max(0, d)}f}"
    if truthy(no_commas):
        s = s.replace(",", "")
    return ("-" if n < 0 else "") + s


@register("NUMBERVALUE")
def f_numbervalue(text, dec_sep=".", group_sep=","):
    s = to_text(text).replace(to_text(group_sep), "").replace(to_text(dec_sep), ".")
    return _num(s)


# ================================================================ 查找与引用
# v2.1 外部文件缓存：
# - _EXTERNAL_BOOKS：按 (路径, mtime) 保留已打开的 openpyxl 工作簿（LRU，最多 4 个），
#   多个 LINK 公式指向同一文件时不再重复打开（此前每次重算都重新打开 N 次）；
# - _EXTERNAL_CACHE：按 (路径, mtime, 工作表, 区域) 缓存读出的二维值（LRU，最多 32 项）；
# - mtime 变化自动失效；文件缺失/竞态删除统一报 #REF!（此前竞态时误报 #VALUE!）。
_EXTERNAL_BOOKS: dict = {}
_EXTERNAL_BOOK_ORDER: list = []
_EXTERNAL_CACHE: dict = {}
_MAX_OPEN_BOOKS = 4
_MAX_RANGE_CACHE = 32


def _external_mtime(path) -> int:
    try:
        return path.stat().st_mtime_ns
    except OSError:
        raise err("REF")


def _open_external_book(path, mtime: int):
    from openpyxl import load_workbook  # noqa: PLC0415

    key = (str(path), mtime)
    if key in _EXTERNAL_BOOKS:
        if _EXTERNAL_BOOK_ORDER and _EXTERNAL_BOOK_ORDER[-1] != key:
            _EXTERNAL_BOOK_ORDER.remove(key)
            _EXTERNAL_BOOK_ORDER.append(key)
        return _EXTERNAL_BOOKS[key]
    wb = load_workbook(path, data_only=True, read_only=True)
    _EXTERNAL_BOOKS[key] = wb
    _EXTERNAL_BOOK_ORDER.append(key)
    while len(_EXTERNAL_BOOK_ORDER) > _MAX_OPEN_BOOKS:
        old_key = _EXTERNAL_BOOK_ORDER.pop(0)
        old_wb = _EXTERNAL_BOOKS.pop(old_key, None)
        if old_wb is not None:
            try:
                old_wb.close()
            except Exception:  # noqa: BLE001
                pass
        # 同步丢弃被逐出文件的范围缓存（按路径前缀匹配）
        for k in [k for k in list(_EXTERNAL_CACHE.keys()) if k[0] == old_key[0]]:
            _EXTERNAL_CACHE.pop(k, None)
    return wb


def _resolve_external_path(file_name, ctx=None):
    """相对路径按当前工作簿所在目录解析，便于示例文件整体搬移。"""
    text = str(file_name or "").strip().strip('"')
    if not text:
        raise err("VALUE")
    path = Path(text).expanduser()
    if not path.is_absolute():
        base = None
        if ctx is not None and getattr(ctx, "engine", None) is not None:
            base = getattr(ctx.engine.model, "path", None)
        path = (Path(base).parent if base else Path.cwd()) / path
    path = path.resolve()
    if not path.is_file():
        raise err("REF")
    return path


def _parse_external_range(cell_range):
    text = str(cell_range or "").strip().replace("$", "").upper()
    if not text:
        return None
    parts = text.split(":", 1)
    first = parse_a1(parts[0])
    last = parse_a1(parts[1] if len(parts) > 1 else parts[0])
    c1, r1 = first if first else (None, None)
    c2, r2 = last if last else (None, None)
    if None in (c1, r1, c2, r2):
        raise err("REF")
    return min(c1, c2), min(r1, r2), max(c1, c2), max(r1, r2)


@register("LINK")
def f_link(file_name, sheet=None, cell_range=None, *, ctx=None):
    """读取外部 xlsx 文件的指定区域，返回二维表格，可直接作为 VLOOKUP 的 table 参数。

    示例：=VLOOKUP(A2,LINK("数据.xlsx","商品数据","A2:C20"),3,FALSE)
    """
    path = _resolve_external_path(file_name, ctx)
    bounds = _parse_external_range(cell_range)
    mtime = _external_mtime(path)
    cache_key = ((str(path), mtime), str(sheet or ""), bounds)
    if cache_key in _EXTERNAL_CACHE:
        return _EXTERNAL_CACHE[cache_key]
    wb = _open_external_book(path, mtime)
    name = str(sheet or "").strip() or wb.sheetnames[0]
    if name not in wb.sheetnames:
        raise err("REF")
    ws = wb[name]
    if bounds:
        c1, r1, c2, r2 = bounds
    else:
        c1, r1 = 1, 1
        c2, r2 = max(1, ws.max_column or 1), max(1, ws.max_row or 1)
    try:
        values = [list(row) for row in ws.iter_rows(
            min_row=r1, max_row=r2, min_col=c1, max_col=c2, values_only=True)]
    except OSError:
        # read_only 工作簿底层文件句柄失效（文件被删除/网络盘断开）→ 重新打开一次
        _EXTERNAL_BOOKS.pop((str(path), mtime), None)
        if (str(path), mtime) in _EXTERNAL_BOOK_ORDER:
            _EXTERNAL_BOOK_ORDER.remove((str(path), mtime))
        wb = _open_external_book(path, _external_mtime(path))
        ws = wb[name]
        values = [list(row) for row in ws.iter_rows(
            min_row=r1, max_row=r2, min_col=c1, max_col=c2, values_only=True)]
    _EXTERNAL_CACHE.pop(cache_key, None)
    _EXTERNAL_CACHE[cache_key] = values
    while len(_EXTERNAL_CACHE) > _MAX_RANGE_CACHE:
        _EXTERNAL_CACHE.pop(next(iter(_EXTERNAL_CACHE)))
    return values


@register("VLOOKUP")
def f_vlookup(lookup, table, col_index, approx=True):
    grid = _grid(table)
    k = int(_num(col_index))
    if k < 1 or not grid or k > len(grid[0]):
        raise err("REF")
    exact = not truthy(approx)
    if exact:
        for row in grid:
            if values_equal(row[0], lookup):
                return row[k - 1]
        raise err("NA")
    best = None
    for row in grid:
        if compare_values(row[0], lookup) <= 0:
            if best is None or compare_values(row[0], best[0]) > 0:
                best = row
    if best is None:
        raise err("NA")
    return best[k - 1]


@register("HLOOKUP")
def f_hlookup(lookup, table, row_index, approx=True):
    grid = _grid(table)
    k = int(_num(row_index))
    if k < 1 or not grid or k > len(grid):
        raise err("REF")
    header = grid[0]
    exact = not truthy(approx)
    if exact:
        for j, v in enumerate(header):
            if values_equal(v, lookup):
                return grid[k - 1][j]
        raise err("NA")
    best = None
    for j, v in enumerate(header):
        if compare_values(v, lookup) <= 0:
            if best is None or compare_values(v, header[best]) > 0:
                best = j
    if best is None:
        raise err("NA")
    return grid[k - 1][best]


@register("XLOOKUP")
def f_xlookup(lookup, lookup_arr, return_arr, if_not_found=None, match_mode=0, search_mode=1):
    la, ra = flatten([lookup_arr]), flatten([return_arr])
    mm = int(_num(match_mode))
    for i, v in enumerate(la):
        hit = False
        if mm == 0:
            hit = values_equal(v, lookup)
        elif mm == -1:
            hit = values_equal(v, lookup) or compare_values(v, lookup) < 0
        elif mm == 1:
            hit = values_equal(v, lookup) or compare_values(v, lookup) > 0
        elif mm == 2:
            pattern = re.escape(to_text(lookup)).replace(r"\*", ".*").replace(r"\?", ".")
            hit = re.fullmatch(pattern, to_text(v), re.IGNORECASE) is not None
        if hit:
            return ra[i] if i < len(ra) else err("REF")
    if if_not_found is not None:
        return if_not_found
    raise err("NA")


@register("MATCH")
def f_match(lookup, array, match_type=1):
    vals = flatten([array])
    mt = int(_num(match_type))
    if mt == 0:
        for i, v in enumerate(vals):
            if isinstance(lookup, str) and ("*" in lookup or "?" in lookup):
                pattern = re.escape(lookup).replace(r"\*", ".*").replace(r"\?", ".")
                if re.fullmatch(pattern, to_text(v), re.IGNORECASE):
                    return i + 1
            elif values_equal(v, lookup):
                return i + 1
        raise err("NA")
    if mt == 1:
        best = None
        for i, v in enumerate(vals):
            if compare_values(v, lookup) <= 0:
                best = i
        if best is None:
            raise err("NA")
        return best + 1
    best = None
    for i, v in enumerate(vals):
        if compare_values(v, lookup) >= 0:
            best = i
            break
    if best is None:
        raise err("NA")
    return best + 1


@register("XMATCH")
def f_xmatch(lookup, array, match_mode=0, search_mode=1):
    return f_match(lookup, array, 0 if int(_num(match_mode)) == 0 else 1)


@register("INDEX")
def f_index(array, row_num, col_num=None):
    grid = _grid(array)
    r = int(_num(row_num))
    if col_num is None:
        if len(grid) == 1:
            row = grid[0]
            if r < 1 or r > len(row):
                raise err("REF")
            return row[r - 1]
        if r < 1 or r > len(grid):
            raise err("REF")
        return grid[r - 1]
    c = int(_num(col_num))
    if r < 1 or r > len(grid) or c < 1 or c > len(grid[0]):
        raise err("REF")
    return grid[r - 1][c - 1]


@register("ROW")
def f_row(ref=None, *, ctx=None):
    if ctx is None:
        raise err("VALUE")
    if ref is None:
        return ctx.current_cell[1]
    return ctx.ref_row(ref)


@register("COLUMN")
def f_column(ref=None, *, ctx=None):
    if ctx is None:
        raise err("VALUE")
    if ref is None:
        return ctx.current_cell[0]
    return ctx.ref_col(ref)


@register("ROWS")
def f_rows(array):
    return len(_grid(array))


@register("COLUMNS")
def f_columns(array):
    return len(_grid(array)[0])


@register("OFFSET")
def f_offset(ref, rows, cols, height=None, width=None, *, ctx=None):
    if ctx is None:
        raise err("VALUE")
    return ctx.offset(ref, int(_num(rows)), int(_num(cols)),
                      None if height is None else int(_num(height)),
                      None if width is None else int(_num(width)))


@register("INDIRECT")
def f_indirect(ref_text, a1=True, *, ctx=None):
    if ctx is None:
        raise err("VALUE")
    return ctx.indirect(to_text(ref_text))


@register("ADDRESS")
def f_address(row, col, abs_num=1, a1=True, sheet=None):
    r, c = int(_num(row)), int(_num(col))
    if r < 1 or c < 1:
        raise err("VALUE")
    mode = int(_num(abs_num))
    col_s = num_to_col(c)
    row_s = str(r)
    if mode in (1, 2):
        col_s = "$" + col_s
    if mode in (1, 3):
        row_s = "$" + row_s
    addr = f"{col_s}{row_s}" if truthy(a1) else f"R{row_s}C{col_s}"
    if sheet is not None:
        addr = f"{to_text(sheet)}!{addr}"
    return addr


@register("TRANSPOSE")
def f_transpose(array):
    grid = _grid(array)
    return [list(col) for col in zip(*grid)]


@register("CHOOSECOLS")
def f_choosecols(array, *cols):
    grid = _grid(array)
    idxs = [int(_num(c)) for c in cols]
    out = []
    for row in grid:
        out.append([row[i - 1] if 0 < i <= len(row) else err("REF") for i in idxs])
    return out


@register("CHOOSEROWS")
def f_chooserows(array, *rows):
    grid = _grid(array)
    idxs = [int(_num(r)) for r in rows]
    return [grid[i - 1] if 0 < i <= len(grid) else [err("REF")] for i in idxs]


@register("FORMULATEXT")
def f_formulatext(ref, *, ctx=None):
    if ctx is None:
        raise err("VALUE")
    return ctx.formula_text(ref)


# ================================================================ 日期时间
_EPOCH = datetime(1899, 12, 30)


def _serial_to_dt(serial):
    return _EPOCH + timedelta(days=float(serial))


def _dt_to_serial(dt):
    return (dt - _EPOCH).total_seconds() / 86400


def _as_serial(v):
    if isinstance(v, datetime):
        return _dt_to_serial(v)
    return _num(v)


@register("DATE")
def f_date(year, month, day):
    y, m, d = int(_num(year)), int(_num(month)), int(_num(day))
    if y < 1900:
        y += 1900
    # 处理月份溢出
    total_months = (y * 12 + (m - 1))
    yy, mm = divmod(total_months, 12)
    dt = datetime(yy, mm + 1, 1) + timedelta(days=d - 1)
    return _dt_to_serial(dt)


@register("TIME")
def f_time(hour, minute, second):
    h, m, s = int(_num(hour)), int(_num(minute)), int(_num(second))
    total = (h * 3600 + m * 60 + s) % 86400
    return total / 86400


@register("NOW", volatile=True)
def f_now(*, ctx=None):
    return _dt_to_serial(ctx.now() if ctx else datetime.now())


@register("TODAY", volatile=True)
def f_today(*, ctx=None):
    dt = ctx.now() if ctx else datetime.now()
    return float(int(_dt_to_serial(dt)))


@register("YEAR")
def f_year(serial):
    return _serial_to_dt(_as_serial(serial)).year


@register("MONTH")
def f_month(serial):
    return _serial_to_dt(_as_serial(serial)).month


@register("DAY")
def f_day(serial):
    return _serial_to_dt(_as_serial(serial)).day


@register("HOUR")
def f_hour(serial):
    return _serial_to_dt(_as_serial(serial)).hour


@register("MINUTE")
def f_minute(serial):
    return _serial_to_dt(_as_serial(serial)).minute


@register("SECOND")
def f_second(serial):
    return _serial_to_dt(_as_serial(serial)).second


@register("WEEKDAY")
def f_weekday(serial, return_type=1):
    dt = _serial_to_dt(_as_serial(serial))
    rt = int(_num(return_type))
    wd = dt.weekday()  # Mon=0
    if rt == 1:
        return (wd + 1) % 7 + 1  # Sun=1
    if rt == 2:
        return wd + 1  # Mon=1
    if rt == 3:
        return wd  # Mon=0
    return wd + 1


@register("WEEKNUM")
def f_weeknum(serial, return_type=1):
    dt = _serial_to_dt(_as_serial(serial))
    return int(dt.strftime("%U")) + 1


@register("DAYS")
def f_days(end, start):
    return int(_as_serial(end)) - int(_as_serial(start))


@register("DAYS360")
def f_days360(start, end, method=False):
    d1 = _serial_to_dt(_as_serial(start))
    d2 = _serial_to_dt(_as_serial(end))
    return (d2.year - d1.year) * 360 + (d2.month - d1.month) * 30 + (d2.day - d1.day)


@register("EDATE")
def f_edate(start, months):
    dt = _serial_to_dt(_as_serial(start))
    m = int(_num(months))
    total = dt.year * 12 + dt.month - 1 + m
    y, mo = divmod(total, 12)
    import calendar
    day = min(dt.day, calendar.monthrange(y, mo + 1)[1])
    return _dt_to_serial(datetime(y, mo + 1, day, dt.hour, dt.minute, dt.second))


@register("EOMONTH")
def f_eomonth(start, months):
    dt = _serial_to_dt(_as_serial(start))
    m = int(_num(months))
    total = dt.year * 12 + dt.month - 1 + m
    y, mo = divmod(total, 12)
    import calendar
    day = calendar.monthrange(y, mo + 1)[1]
    return float(int(_dt_to_serial(datetime(y, mo + 1, day))))


@register("DATEDIF")
def f_datedif(start, end, unit):
    d1 = _serial_to_dt(_as_serial(start))
    d2 = _serial_to_dt(_as_serial(end))
    u = to_text(unit).upper()
    if d2 < d1:
        raise err("NUM")
    if u == "Y":
        return d2.year - d1.year - ((d2.month, d2.day) < (d1.month, d1.day))
    if u == "M":
        return (d2.year - d1.year) * 12 + d2.month - d1.month - (d2.day < d1.day)
    if u == "D":
        return (d2 - d1).days
    if u == "MD":
        return (d2.day - d1.day) % 31
    if u == "YM":
        return (d2.month - d1.month) % 12
    if u == "YD":
        return (d2 - d1.replace(year=d2.year)).days % 365
    raise err("NUM")


@register("DATEVALUE")
def f_datevalue(text):
    s = to_text(text)
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%m/%d/%Y", "%d-%m-%Y", "%Y-%m-%d %H:%M:%S"):
        try:
            return float(int(_dt_to_serial(datetime.strptime(s, fmt))))
        except ValueError:
            continue
    raise err("VALUE")


@register("TIMEVALUE")
def f_timevalue(text):
    s = to_text(text)
    for fmt in ("%H:%M:%S", "%H:%M"):
        try:
            dt = datetime.strptime(s, fmt)
            return (dt.hour * 3600 + dt.minute * 60 + dt.second) / 86400
        except ValueError:
            continue
    raise err("VALUE")


@register("WORKDAY")
def f_workday(start, days, holidays=None):
    dt = _serial_to_dt(_as_serial(start))
    n = int(_num(days))
    step = 1 if n >= 0 else -1
    hol = {_serial_to_dt(_as_serial(h)).date() for h in flatten([holidays]) if h is not None} if holidays else set()
    remaining = abs(n)
    while remaining > 0:
        dt += timedelta(days=step)
        if dt.weekday() < 5 and dt.date() not in hol:
            remaining -= 1
    return float(int(_dt_to_serial(dt)))


@register("NETWORKDAYS")
def f_networkdays(start, end, holidays=None):
    d1 = _serial_to_dt(_as_serial(start)).date()
    d2 = _serial_to_dt(_as_serial(end)).date()
    hol = {_serial_to_dt(_as_serial(h)).date() for h in flatten([holidays]) if h is not None} if holidays else set()
    count, cur = 0, d1
    step = 1 if d2 >= d1 else -1
    while (cur <= d2 if step > 0 else cur >= d2):
        if cur.weekday() < 5 and cur not in hol:
            count += 1
        cur += timedelta(days=step)
    return count


# ================================================================ 财务
@register("PMT")
def f_pmt(rate, nper, pv, fv=0, type_=0):
    r, n, p = _num(rate), _num(nper), _num(pv)
    f, t = _num(fv), _num(type_)
    if r == 0:
        return -(p + f) / n
    factor = (1 + r) ** n
    return -(r * (p * factor + f)) / ((1 + r * t) * (factor - 1))


@register("FV")
def f_fv(rate, nper, pmt, pv=0, type_=0):
    r, n, pm = _num(rate), _num(nper), _num(pmt)
    p, t = _num(pv), _num(type_)
    if r == 0:
        return -(p + pm * n)
    factor = (1 + r) ** n
    return -(p * factor + pm * (1 + r * t) * (factor - 1) / r)


@register("PV")
def f_pv(rate, nper, pmt, fv=0, type_=0):
    r, n, pm = _num(rate), _num(nper), _num(pmt)
    f, t = _num(fv), _num(type_)
    if r == 0:
        return -(f + pm * n)
    factor = (1 + r) ** n
    return -(f + pm * (1 + r * t) * (factor - 1) / r) / factor


@register("NPER")
def f_nper(rate, pmt, pv, fv=0, type_=0):
    r, pm, p = _num(rate), _num(pmt), _num(pv)
    f, t = _num(fv), _num(type_)
    if r == 0:
        if pm == 0:
            raise err("NUM")
        return -(p + f) / pm
    x = (pm * (1 + r * t) - f * r) / (p * r + pm * (1 + r * t))
    if x <= 0:
        raise err("NUM")
    return math.log(x) / math.log(1 + r)


@register("RATE")
def f_rate(nper, pmt, pv, fv=0, type_=0, guess=0.1):
    n, pm, p = _num(nper), _num(pmt), _num(pv)
    f, t, r = _num(fv), _num(type_), _num(guess)
    for _ in range(100):
        if abs(r) < 1e-12:
            val = p + pm * n + f
            deriv = pm * n * (n - 1) / 2 + p * n
        else:
            factor = (1 + r) ** n
            val = p * factor + pm * (1 + r * t) * (factor - 1) / r + f
            dfactor = n * (1 + r) ** (n - 1)
            deriv = p * dfactor + pm * t * (factor - 1) / r + pm * (1 + r * t) * (dfactor * r - (factor - 1)) / r ** 2
        if deriv == 0:
            raise err("NUM")
        new_r = r - val / deriv
        if abs(new_r - r) < 1e-10:
            return new_r
        r = new_r
    raise err("NUM")


@register("NPV")
def f_npv(rate, *values):
    r = _num(rate)
    total = 0
    for i, v in enumerate(numeric_args(values)):
        total += v / (1 + r) ** (i + 1)
    return total


@register("IRR")
def f_irr(values, guess=0.1):
    flows = numeric_args([values])
    r = _num(guess)
    for _ in range(200):
        val = sum(cf / (1 + r) ** i for i, cf in enumerate(flows))
        deriv = sum(-i * cf / (1 + r) ** (i + 1) for i, cf in enumerate(flows))
        if deriv == 0:
            raise err("NUM")
        new_r = r - val / deriv
        if abs(new_r - r) < 1e-10:
            return new_r
        r = new_r
    raise err("NUM")


@register("SLN")
def f_sln(cost, salvage, life):
    c, s, l = _num(cost), _num(salvage), _num(life)
    if l == 0:
        raise err("DIV")
    return (c - s) / l


@register("SYD")
def f_syd(cost, salvage, life, per):
    c, s, l, p = _num(cost), _num(salvage), _num(life), _num(per)
    return (c - s) * (l - p + 1) / (l * (l + 1) / 2)


@register("DB")
def f_db(cost, salvage, life, period, month=12):
    c, s, l, p, m = _num(cost), _num(salvage), _num(life), int(_num(period)), _num(month)
    if c == 0:
        return 0
    rate = round(1 - (s / c) ** (1 / l), 3)
    total = 0
    for i in range(1, p + 1):
        if i == 1:
            dep = c * rate * m / 12
        elif i == l + 1:
            dep = (c - total) * rate * (12 - m) / 12
        else:
            dep = (c - total) * rate
        total += dep
    return dep


# ================================================================ 信息
@register("ISBLANK")
def f_isblank(v):
    return v is None or v == ""


@register("ISNUMBER")
def f_isnumber(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


@register("ISTEXT")
def f_istext(v):
    return isinstance(v, str)


@register("ISNONTEXT")
def f_isnontext(v):
    return not isinstance(v, str)


@register("ISLOGICAL")
def f_islogical(v):
    return isinstance(v, bool)


@register("ISERROR")
def f_iserror(v):
    return is_error(v)


@register("ISERR")
def f_iserr(v):
    return is_error(v) and v.code != "#N/A"


@register("ISNA")
def f_isna(v):
    return is_error(v) and v.code == "#N/A"


@register("ISEVEN")
def f_iseven(v):
    return int(_num(v)) % 2 == 0


@register("ISODD")
def f_isodd(v):
    return int(_num(v)) % 2 == 1


@register("ISREF")
def f_isref(v):
    return False  # 引擎传入的是值；引用判断由 AST 层处理


@register("TYPE")
def f_type(v):
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return 1
    if isinstance(v, str):
        return 2
    if isinstance(v, bool):
        return 4
    if is_error(v):
        return 16
    if isinstance(v, list):
        return 64
    return 1


@register("ERROR.TYPE")
def f_errortype(v):
    codes = {"#NULL!": 1, "#DIV/0!": 2, "#VALUE!": 3, "#REF!": 4, "#NAME?": 5,
             "#NUM!": 6, "#N/A": 7, "#GETTING_DATA": 8}
    if is_error(v) and v.code in codes:
        return codes[v.code]
    raise err("NA")


@register("NA")
def f_na():
    raise err("NA")


@register("CELL")
def f_cell(info_type, ref=None, *, ctx=None):
    t = to_text(info_type).lower()
    if ctx is None:
        raise err("VALUE")
    return ctx.cell_info(t, ref)


@register("SHEET")
def f_sheet(ref=None, *, ctx=None):
    if ctx is None:
        return 1
    return ctx.sheet_index(ref)


@register("SHEETS")
def f_sheets(ref=None, *, ctx=None):
    if ctx is None:
        return 1
    return ctx.sheet_count()


# ================================================================ 工程（部分）
@register("DEC2BIN")
def f_dec2bin(x, places=None):
    n = int(_num(x))
    s = bin(n & 0x1FF)[2:] if n < 0 else bin(n)[2:]
    if places:
        s = s.zfill(int(_num(places)))
    return s


@register("DEC2HEX")
def f_dec2hex(x, places=None):
    n = int(_num(x))
    s = hex(n & 0xFFFFFFFFFF)[2:].upper() if n < 0 else hex(n)[2:].upper()
    if places:
        s = s.zfill(int(_num(places)))
    return s


@register("DEC2OCT")
def f_dec2oct(x, places=None):
    n = int(_num(x))
    s = oct(n & 0o7777777777)[2:] if n < 0 else oct(n)[2:]
    if places:
        s = s.zfill(int(_num(places)))
    return s


@register("BIN2DEC")
def f_bin2dec(x):
    s = to_text(x)
    n = int(s, 2)
    if len(s) == 10 and s[0] == "1":
        n -= 1024
    return n


@register("HEX2DEC")
def f_hex2dec(x):
    s = to_text(x)
    n = int(s, 16)
    if len(s) == 10 and s[0].upper() in "89ABCDEF":
        n -= 1 << 40
    return n


@register("OCT2DEC")
def f_oct2dec(x):
    s = to_text(x)
    n = int(s, 8)
    if len(s) == 10 and s[0] == "7":
        n -= 1 << 30
    return n


@register("BITAND")
def f_bitand(a, b):
    return int(_num(a)) & int(_num(b))


@register("BITOR")
def f_bitor(a, b):
    return int(_num(a)) | int(_num(b))


@register("BITXOR")
def f_bitxor(a, b):
    return int(_num(a)) ^ int(_num(b))


@register("BITLSHIFT")
def f_bitlshift(a, n):
    return int(_num(a)) << int(_num(n))


@register("BITRSHIFT")
def f_bitrshift(a, n):
    return int(_num(a)) >> int(_num(n))


@register("DELTA")
def f_delta(a, b=0):
    return 1 if _num(a) == _num(b) else 0


@register("GESTEP")
def f_gestep(a, step=0):
    return 1 if _num(a) >= _num(step) else 0


@register("CONVERT")
def f_convert(x, from_unit, to_unit):
    # 常用单位换算（长度/重量/时间/温度子集）
    length = {"m": 1, "km": 1000, "cm": 0.01, "mm": 0.001, "mi": 1609.344,
              "yd": 0.9144, "ft": 0.3048, "in": 0.0254}
    mass = {"kg": 1, "g": 0.001, "lbm": 0.45359237, "ozm": 0.028349523125}
    time = {"s": 1, "min": 60, "hr": 3600, "day": 86400, "yr": 31557600}
    n = _num(x)
    fu, tu = to_text(from_unit), to_text(to_unit)
    for table in (length, mass, time):
        if fu in table and tu in table:
            return n * table[fu] / table[tu]
    temp = {"C", "F", "K"}
    if fu in temp and tu in temp:
        c = n if fu == "C" else (n - 32) * 5 / 9 if fu == "F" else n - 273.15
        return c if tu == "C" else c * 9 / 5 + 32 if tu == "F" else c + 273.15
    raise err("NA")


# ================================================================ 数据库（简化）
@register("DSUM")
def f_dsum(database, field, criteria):
    return _db_op(database, field, criteria, "sum")


@register("DCOUNT")
def f_dcount(database, field, criteria):
    return _db_op(database, field, criteria, "count")


@register("DAVERAGE")
def f_daverage(database, field, criteria):
    return _db_op(database, field, criteria, "avg")


@register("DMAX")
def f_dmax(database, field, criteria):
    return _db_op(database, field, criteria, "max")


@register("DMIN")
def f_dmin(database, field, criteria):
    return _db_op(database, field, criteria, "min")


def _db_op(database, field, criteria, op):
    grid = _grid(database)
    if len(grid) < 2:
        raise err("VALUE")
    header = grid[0]
    if isinstance(field, (int, float)):
        col = int(field) - 1
    else:
        fname = to_text(field)
        col = next((i for i, h in enumerate(header) if to_text(h) == fname), None)
        if col is None:
            raise err("VALUE")
    crit_grid = _grid(criteria)
    crit_header = crit_grid[0]
    crit_rows = crit_grid[1:]
    vals = []
    for row in grid[1:]:
        match_any = False
        for crow in crit_rows:
            ok = True
            for j, cv in enumerate(crow):
                if cv is None or cv == "":
                    continue
                h = to_text(crit_header[j]) if j < len(crit_header) else ""
                ci = next((i for i, hh in enumerate(header) if to_text(hh) == h), None)
                if ci is None or not _criteria_match(row[ci] if ci < len(row) else None, cv):
                    ok = False
                    break
            if ok:
                match_any = True
                break
        if match_any:
            v = row[col] if col < len(row) else None
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                vals.append(v)
    if op == "sum":
        return sum(vals)
    if op == "count":
        return len(vals)
    if op == "avg":
        if not vals:
            raise err("DIV")
        return sum(vals) / len(vals)
    if op == "max":
        return max(vals) if vals else 0
    if op == "min":
        return min(vals) if vals else 0
    raise err("VALUE")


def call_function(name, args, ctx=None):
    """引擎调用入口：未知函数返回 #NAME?，参数错误转 #VALUE!。"""
    fn = FUNCS.get(name.upper())
    if fn is None:
        return err("NAME")
    import inspect
    try:
        sig = inspect.signature(fn)
        if any(p.kind == inspect.Parameter.KEYWORD_ONLY and p.name == "ctx"
               for p in sig.parameters.values()):
            return fn(*args, ctx=ctx)
        return fn(*args)
    except ExcelError as e:
        return e
    except (TypeError, ValueError, ZeroDivisionError, OverflowError):
        return err("VALUE")
    except IndexError:
        return err("REF")
