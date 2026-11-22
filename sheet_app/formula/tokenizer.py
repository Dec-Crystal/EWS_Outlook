# -*- coding: utf-8 -*-
"""Excel 公式词法分析（参考 openpyxl/pycel 的 tokenizer 设计）。"""
from __future__ import annotations

import re
from dataclasses import dataclass

from .errors import ERRORS, ExcelError


@dataclass
class Token:
    type: str      # NUMBER STRING BOOL ERROR NAME OP LPAREN RPAREN LBRACE RBRACE COMMA SEMI EOF
    value: object
    pos: int = 0


_NUM_RE = re.compile(r"(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?")
_NAME_RE = re.compile(r"[A-Za-z_\u4e00-\u9fff$][A-Za-z0-9_\u4e00-\u9fff.$]*")
_ERROR_RE = re.compile(r"#(DIV/0!|N/A|NAME\?|NULL!|NUM!|REF!|VALUE!|CIRCULAR!|CALC!|SPILL!|GETTING_DATA)")
_ERR_MAP = {"#DIV/0!": "DIV", "#N/A": "NA", "#NAME?": "NAME", "#NULL!": "NULL",
            "#NUM!": "NUM", "#REF!": "REF", "#VALUE!": "VALUE",
            "#CIRCULAR!": "CIRCULAR", "#CALC!": "CALC"}


def tokenize(text: str) -> list:
    tokens = []
    i, n = 0, len(text)
    while i < n:
        c = text[i]
        if c in " \t\r\n":
            i += 1
            continue
        if c == '"':
            j = i + 1
            buf = []
            while j < n:
                if text[j] == '"':
                    if j + 1 < n and text[j + 1] == '"':
                        buf.append('"')
                        j += 2
                        continue
                    break
                buf.append(text[j])
                j += 1
            if j >= n:
                raise ValueError("字符串未闭合")
            tokens.append(Token("STRING", "".join(buf), i))
            i = j + 1
            continue
        m = _ERROR_RE.match(text, i)
        if m:
            tokens.append(Token("ERROR", ERRORS[_ERR_MAP[m.group(0)]], i))
            i = m.end()
            continue
        m = _NUM_RE.match(text, i)
        if m and (c.isdigit() or c == "."):
            s = m.group(0)
            val = float(s) if ("." in s or "e" in s.lower()) else int(s)
            tokens.append(Token("NUMBER", val, i))
            i = m.end()
            continue
        m = _NAME_RE.match(text, i)
        if m:
            word = m.group(0)
            up = word.upper()
            if up in ("TRUE", "FALSE"):
                tokens.append(Token("BOOL", up == "TRUE", i))
            else:
                tokens.append(Token("NAME", word, i))
            i = m.end()
            continue
        if c == "(":
            tokens.append(Token("LPAREN", c, i)); i += 1; continue
        if c == ")":
            tokens.append(Token("RPAREN", c, i)); i += 1; continue
        if c == "{":
            tokens.append(Token("LBRACE", c, i)); i += 1; continue
        if c == "}":
            tokens.append(Token("RBRACE", c, i)); i += 1; continue
        if c == ",":
            tokens.append(Token("COMMA", c, i)); i += 1; continue
        if c == ";":
            tokens.append(Token("SEMI", c, i)); i += 1; continue
        two = text[i:i + 2]
        if two in ("<=", ">=", "<>"):
            tokens.append(Token("OP", two, i)); i += 2; continue
        if c in "+-*/^&=<>%!:":
            tokens.append(Token("OP", c, i)); i += 1; continue
        raise ValueError(f"无法识别的字符 {c!r}（位置 {i}）")
    tokens.append(Token("EOF", None, n))
    return tokens
