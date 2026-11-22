# -*- coding: utf-8 -*-
"""Excel 错误值与类型语义。"""
from __future__ import annotations

import math


class ExcelError(Exception):
    """Excel 错误值（#DIV/0! 等），可在公式中传播。"""

    def __init__(self, code: str):
        self.code = code
        super().__init__(code)

    def __str__(self):
        return self.code

    def __repr__(self):
        return f"ExcelError({self.code})"

    def __eq__(self, other):
        return isinstance(other, ExcelError) and other.code == self.code

    def __hash__(self):
        return hash(self.code)


ERRORS = {
    "DIV": ExcelError("#DIV/0!"),
    "NA": ExcelError("#N/A"),
    "NAME": ExcelError("#NAME?"),
    "NULL": ExcelError("#NULL!"),
    "NUM": ExcelError("#NUM!"),
    "REF": ExcelError("#REF!"),
    "VALUE": ExcelError("#VALUE!"),
    "CIRCULAR": ExcelError("#CIRCULAR!"),
    "CALC": ExcelError("#CALC!"),
}

ERROR_CODES = {e.code for e in ERRORS.values()}


def is_error(v) -> bool:
    return isinstance(v, ExcelError)


def err(code: str) -> ExcelError:
    return ERRORS.get(code, ERRORS["VALUE"])


# ---------------------------------------------------------------- 类型转换
def to_number(v):
    """Excel 数值语义：bool→1/0，数字字符串→数值，空→0，其余 #VALUE!。"""
    if is_error(v):
        return v
    if v is None or v == "":
        return 0
    if isinstance(v, bool):
        return 1 if v else 0
    if isinstance(v, (int, float)):
        return v
    if isinstance(v, str):
        s = v.strip().replace(",", "")
        if s.endswith("%"):
            try:
                return float(s[:-1]) / 100
            except ValueError:
                return err("VALUE")
        try:
            return float(s) if ("." in s or "e" in s.lower()) else int(s)
        except ValueError:
            try:
                return float(s)
            except ValueError:
                return err("VALUE")
    return err("VALUE")


def to_text(v) -> str:
    if is_error(v):
        return v.code
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float):
        if v == int(v) and abs(v) < 1e15:
            return str(int(v))
        return repr(v)
    return str(v)


def to_bool(v):
    if is_error(v):
        return v
    if v is None or v == "":
        return False
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return v != 0
    if isinstance(v, str):
        if v.upper() == "TRUE":
            return True
        if v.upper() == "FALSE":
            return False
        return err("VALUE")
    return err("VALUE")


def truthy(v) -> bool:
    """IF/AND/OR 等逻辑判断：错误传播，0/空/FALSE 为假。"""
    if is_error(v):
        raise v
    b = to_bool(v)
    if is_error(b):
        raise b
    return bool(b)


# ---------------------------------------------------------------- 比较
def _type_rank(v):
    if v is None or v == "":
        return 0
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return 1
    if isinstance(v, str):
        return 2
    if isinstance(v, bool):
        return 3
    return 4


def compare_values(a, b) -> int:
    """Excel 排序/比较语义：数字 < 文本 < 逻辑；空最小。返回 -1/0/1。"""
    if is_error(a):
        raise a
    if is_error(b):
        raise b
    ra, rb = _type_rank(a), _type_rank(b)
    if ra != rb:
        return -1 if ra < rb else 1
    if ra == 0:
        return 0
    if ra == 1:
        return -1 if a < b else (1 if a > b else 0)
    if ra == 2:
        sa, sb = a.casefold(), b.casefold()
        return -1 if sa < sb else (1 if sa > sb else 0)
    return -1 if (not a and b) else (1 if (a and not b) else 0)


def values_equal(a, b) -> bool:
    if is_error(a) or is_error(b):
        return False
    if (a is None or a == "") and (b is None or b == ""):
        return True
    if isinstance(a, str) and isinstance(b, str):
        return a.casefold() == b.casefold()
    if isinstance(a, bool) or isinstance(b, bool):
        return to_bool(a) == to_bool(b) if not is_error(to_bool(a)) and not is_error(to_bool(b)) else False
    na, nb = to_number(a), to_number(b)
    if is_error(na) or is_error(nb):
        return a == b
    return na == nb


# ---------------------------------------------------------------- 算术
def arith(op: str, a, b):
    if is_error(a):
        return a
    if is_error(b):
        return b
    if op == "&":
        # 文本连接：None 视为空串（与 Excel 一致）
        return to_text(a) + to_text(b)
    x, y = to_number(a), to_number(b)
    if is_error(x):
        return x
    if is_error(y):
        return y
    try:
        if op == "+":
            return x + y
        if op == "-":
            return x - y
        if op == "*":
            return x * y
        if op == "/":
            if y == 0:
                return err("DIV")
            return x / y
        if op == "^":
            r = x ** y
            if isinstance(r, complex):
                return err("NUM")
            return r
        if op == "&":
            return to_text(a) + to_text(b)
    except (OverflowError, ValueError):
        return err("NUM")
    return err("VALUE")


def flatten(args):
    """把参数（含区域二维列表）展平为一维值列表。"""
    out = []
    for a in args:
        if isinstance(a, (list, tuple)):
            for row in a:
                if isinstance(row, (list, tuple)):
                    out.extend(row)
                else:
                    out.append(row)
        else:
            out.append(a)
    return out


def numeric_args(args):
    """聚合函数用：展平后仅保留数字（忽略文本/逻辑/空），错误传播。"""
    nums = []
    for v in flatten(args):
        if is_error(v):
            raise v
        if isinstance(v, bool):
            continue
        if isinstance(v, (int, float)):
            nums.append(v)
        elif isinstance(v, str) and v.strip():
            n = to_number(v)
            if not is_error(n):
                nums.append(n)
    return nums
