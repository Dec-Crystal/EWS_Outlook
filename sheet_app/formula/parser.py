# -*- coding: utf-8 -*-
"""Excel 公式语法解析 → AST。

节点：('lit',v) ('err',ExcelError) ('ref',sheet|None,a1) ('name',s)
      ('range',sheet|None,a1,b1) ('bin',op,l,r) ('un',op,x) ('pct',x)
      ('call',name,args) ('array',rows)
引用形式：A1、$A$1、A1:B10、Sheet1!A1、'My Sheet'!A1:B2、A:A、1:10
"""
from __future__ import annotations

import re

from .errors import ERRORS
from .tokenizer import tokenize

_CELL_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d{1,7})$")
_COL_RE = re.compile(r"^\$?([A-Za-z]{1,3})$")
_ROW_RE = re.compile(r"^\$?(\d{1,7})$")


def col_to_num(col: str) -> int:
    n = 0
    for ch in col.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def num_to_col(n: int) -> str:
    s = ""
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def parse_a1(a1: str):
    """返回 (col, row)，整列/整行用 None 占位。"""
    m = _CELL_RE.match(a1)
    if m:
        return col_to_num(m.group(1)), int(m.group(2))
    m = _COL_RE.match(a1)
    if m:
        return col_to_num(m.group(1)), None
    m = _ROW_RE.match(a1)
    if m:
        return None, int(m.group(1))
    return None


class Parser:
    def __init__(self, text: str):
        self.tokens = tokenize(text)
        self.i = 0

    def peek(self):
        return self.tokens[self.i]

    def next(self):
        t = self.tokens[self.i]
        self.i += 1
        return t

    def expect(self, ttype):
        t = self.next()
        if t.type != ttype:
            raise ValueError(f"期望 {ttype}，得到 {t.type}({t.value!r})")
        return t

    # ---------------------------------------------------------- 入口
    def parse(self):
        node = self.expr(0)
        if self.peek().type != "EOF":
            raise ValueError(f"公式末尾有多余内容: {self.peek().value!r}")
        return node

    # ---------------------------------------------------------- Pratt
    PREC = {"=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1,
            "&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5}

    def expr(self, min_prec: int):
        left = self.prefix()
        while True:
            t = self.peek()
            if t.type == "OP" and t.value == "%":
                self.next()
                left = ("pct", left)
                continue
            if t.type != "OP" or t.value not in self.PREC:
                break
            prec = self.PREC[t.value]
            if prec < min_prec:
                break
            op = self.next().value
            right_prec = prec if op == "^" else prec + 1
            right = self.expr(right_prec)
            left = ("bin", op, left, right)
        return left

    def prefix(self):
        t = self.peek()
        if t.type == "OP" and t.value in ("-", "+"):
            self.next()
            operand = self.expr(6)
            return ("un", t.value, operand)
        if t.type == "NUMBER":
            self.next()
            return ("lit", t.value)
        if t.type == "STRING":
            self.next()
            return ("lit", t.value)
        if t.type == "BOOL":
            self.next()
            return ("lit", t.value)
        if t.type == "ERROR":
            self.next()
            return ("err", t.value)
        if t.type == "LPAREN":
            self.next()
            node = self.expr(0)
            self.expect("RPAREN")
            return node
        if t.type == "LBRACE":
            return self.array_literal()
        if t.type == "NAME":
            return self.name_or_ref()
        raise ValueError(f"意外的记号 {t.type}({t.value!r})")

    def array_literal(self):
        self.expect("LBRACE")
        rows, row = [], []
        while True:
            t = self.peek()
            if t.type == "RBRACE":
                self.next()
                break
            row.append(self.expr(0))
            t = self.peek()
            if t.type == "COMMA":
                self.next()
                continue
            if t.type == "SEMI":
                self.next()
                rows.append(row)
                row = []
                continue
            if t.type == "RBRACE":
                continue
            raise ValueError("数组常量语法错误")
        rows.append(row)
        return ("array", rows)

    # ---------------------------------------------------------- 引用/名称/函数
    def name_or_ref(self):
        start = self.i
        sheet, first = self._read_ref_part()
        t = self.peek()
        if t.type == "OP" and t.value == ":":
            self.next()
            sheet2, second = self._read_ref_part()
            if sheet2 and sheet and sheet2 != sheet:
                raise ValueError("区域两端工作表不一致")
            return ("range", sheet or sheet2, first, second)
        if t.type == "LPAREN":
            if sheet is not None:
                raise ValueError("函数名不能带工作表前缀")
            self.next()
            args = []
            if self.peek().type != "RPAREN":
                while True:
                    args.append(self.expr(0))
                    if self.peek().type == "COMMA":
                        self.next()
                        continue
                    break
            self.expect("RPAREN")
            return ("call", first.upper(), args)
        # 普通引用或定义名称
        if sheet is None and parse_a1(first) is not None:
            return ("ref", None, first)
        if sheet is not None:
            return ("ref", sheet, first)
        # 回退：当作名称
        self.i = start
        name = self.next().value
        return ("name", name)

    def _read_ref_part(self):
        """读取 [sheet!]a1 片段，返回 (sheet|None, a1text)。"""
        t = self.next()
        if t.type == "STRING":
            # 'Sheet Name'!A1
            if self.peek().type == "OP" and self.peek().value == "!":
                self.next()
                cell = self.next()
                if cell.type != "NAME":
                    raise ValueError("工作表引用后应为单元格")
                return t.value, cell.value
            raise ValueError("字符串后缺少 ! 引用")
        if t.type != "NAME":
            raise ValueError(f"期望名称/引用，得到 {t.type}")
        if self.peek().type == "OP" and self.peek().value == "!":
            self.next()
            cell = self.next()
            if cell.type != "NAME":
                raise ValueError("工作表引用后应为单元格")
            return t.value, cell.value
        return None, t.value


def parse(text: str):
    return Parser(text).parse()


def collect_refs(node, out=None):
    """收集 AST 中的引用/区域/名称，供依赖图使用。"""
    if out is None:
        out = {"refs": [], "ranges": [], "names": []}
    if not isinstance(node, tuple):
        return out
    kind = node[0]
    if kind == "ref":
        out["refs"].append((node[1], node[2]))
    elif kind == "range":
        out["ranges"].append((node[1], node[2], node[3]))
    elif kind == "name":
        out["names"].append(node[1])
    elif kind == "bin":
        collect_refs(node[2], out)
        collect_refs(node[3], out)
    elif kind in ("un", "pct"):
        collect_refs(node[1], out)
    elif kind == "call":
        for a in node[2]:
            collect_refs(a, out)
    elif kind == "array":
        for row in node[1]:
            for a in row:
                collect_refs(a, out)
    return out
