# -*- coding: utf-8 -*-
"""Excel 数字格式渲染（number format）。

支持：0 # ? 占位、千分位、小数位、%、科学计数、日期时间码（yyyy/mm/dd/hh/mm/ss）、
文本段 @、条件分段 [>100]...、颜色段 [Red]、字面量与转义、正;负;零;文本 四段。
"""
from __future__ import annotations

import re
from datetime import datetime, timedelta

from .formula.errors import is_error, to_text

_EPOCH = datetime(1899, 12, 30)

_DATE_CODES = re.compile(r"y{1,4}|m{1,5}|d{1,4}|h{1,2}|H{1,2}|s{1,2}|AM/PM|am/pm|A/P")
_COLOR_RE = re.compile(r"^\[(Red|Green|Blue|Yellow|Magenta|Cyan|White|Black|Color\d+)\]", re.I)
_COND_RE = re.compile(r"^\[([<>]=?|=)(-?\d+(?:\.\d+)?)\]")

BUILTIN = {
    0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00",
    9: "0%", 10: "0.00%", 11: "0.00E+00", 12: "# ?/?", 13: "# ??/??",
    14: "mm/dd/yy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy",
    18: "h:mm AM/PM", 19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss",
    22: "m/d/yy h:mm", 37: "#,##0 ;(#,##0)", 38: "#,##0 ;[Red](#,##0)",
    39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)",
    44: "_($* #,##0.00_);_($* (#,##0.00);_($* \"-\"??_);_(@_)",
    45: "mm:ss", 46: "[h]:mm:ss", 47: "mmss.0", 48: "##0.0E+0", 49: "@",
}


def _split_sections(fmt: str):
    """按分号分段（忽略引号/转义内的分号）。"""
    parts, buf, i, n = [], [], 0, len(fmt)
    while i < n:
        c = fmt[i]
        if c == '"':
            j = i + 1
            while j < n and fmt[j] != '"':
                j += 1
            buf.append(fmt[i:j + 1])
            i = j + 1
            continue
        if c == "\\" and i + 1 < n:
            buf.append(fmt[i:i + 2])
            i += 2
            continue
        if c == ";":
            parts.append("".join(buf))
            buf = []
            i += 1
            continue
        buf.append(c)
        i += 1
    parts.append("".join(buf))
    return parts


def _is_date_format(section: str) -> bool:
    stripped = re.sub(r'"[^"]*"|\\.|\\\S|\[[^\]]*\]', "", section)
    if re.search(r"[yYdDhHsS]|AM/PM|am/pm|A/P", stripped):
        return True
    # m/mm 作为月份（非科学计数尾数）也视为日期
    if re.search(r"(?<![eE0#.])m{1,5}(?![eE])", stripped):
        return True
    return False


def _render_date(value: float, section: str) -> str:
    try:
        dt = _EPOCH + timedelta(days=float(value))
    except (OverflowError, ValueError):
        return "######"
    out = []
    i, n = 0, len(section)
    minute_is_month = False
    # 判断 m 是月份还是分钟：紧跟 h 或后跟 s 的 m 为分钟
    tokens = []
    while i < n:
        c = section[i]
        if c == '"':
            j = section.find('"', i + 1)
            tokens.append(("lit", section[i + 1:j]))
            i = j + 1
            continue
        if c == "\\":
            tokens.append(("lit", section[i + 1:i + 2]))
            i += 2
            continue
        if c == "[":
            j = section.find("]", i)
            inner = section[i + 1:j]
            if inner.lower() in ("h", "hh", "m", "mm", "s", "ss"):
                tokens.append(("elapsed", inner.lower()))
            i = j + 1
            continue
        m = _DATE_CODES.match(section, i)
        if m:
            tokens.append(("code", m.group(0)))
            i = m.end()
            continue
        tokens.append(("lit", c))
        i += 1
    # 标记分钟 m
    for idx, (kind, val) in enumerate(tokens):
        if kind == "code" and val.lower().startswith("m") and not val.lower().startswith("mmmmm"):
            prev_code = next((t[1] for t in reversed(tokens[:idx]) if t[0] == "code"), "")
            next_code = next((t[1] for t in tokens[idx + 1:] if t[0] == "code"), "")
            if prev_code.lower().startswith("h") or next_code.lower().startswith("s"):
                tokens[idx] = ("minute", val)
    for kind, val in tokens:
        if kind == "lit":
            out.append(val)
        elif kind == "elapsed":
            total = float(value)
            if val.startswith("h"):
                out.append(str(int(total * 24)).zfill(len(val)))
            elif val.startswith("m"):
                out.append(str(int(total * 1440)).zfill(len(val)))
            else:
                out.append(str(int(total * 86400)).zfill(len(val)))
        elif kind == "minute":
            out.append(str(dt.minute).zfill(len(val)))
        elif kind == "code":
            v = val
            low = v.lower()
            if low.startswith("y"):
                out.append(str(dt.year)[-len(v):] if len(v) == 2 else str(dt.year).zfill(len(v)))
            elif low.startswith("d"):
                names = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
                full = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
                if len(v) == 3:
                    out.append(names[dt.weekday()])
                elif len(v) >= 4:
                    out.append(full[dt.weekday()])
                else:
                    out.append(str(dt.day).zfill(len(v)))
            elif low.startswith("h"):
                h = dt.hour
                if "am/pm" in section.lower() or "a/p" in section.lower():
                    h = h % 12 or 12
                out.append(str(h).zfill(len(v)))
            elif low.startswith("s"):
                out.append(str(dt.second).zfill(len(v)))
            elif low.startswith("m"):
                months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
                          "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
                fullm = ["January", "February", "March", "April", "May", "June",
                         "July", "August", "September", "October", "November", "December"]
                if len(v) == 3:
                    out.append(months[dt.month - 1])
                elif len(v) == 4:
                    out.append(fullm[dt.month - 1])
                elif len(v) == 5:
                    out.append(fullm[dt.month - 1][0])
                else:
                    out.append(str(dt.month).zfill(len(v)))
            elif v in ("AM/PM", "am/pm"):
                out.append("AM" if dt.hour < 12 else "PM" if v.isupper() else
                           ("am" if dt.hour < 12 else "pm"))
            elif v == "A/P":
                out.append("A" if dt.hour < 12 else "P")
    return "".join(out)


def _render_number(value: float, section: str) -> str:
    # 提取颜色/条件前缀
    section = _COLOR_RE.sub("", section)
    section = _COND_RE.sub("", section)
    if not section or section == "General":
        if isinstance(value, float) and value == int(value) and abs(value) < 1e15:
            return str(int(value))
        return to_text(value)
    # 百分比
    percent = "%" in re.sub(r'"[^"]*"|\\.', "", section)
    if percent:
        value = value * 100
    # 科学计数
    sci = re.search(r"[eE][+-]?0+", re.sub(r'"[^"]*"|\\.', "", section))
    if sci:
        decimals = 0
        mant = section[:sci.start()]
        dm = re.search(r"\.(0+|#+)", mant)
        if dm:
            decimals = len(dm.group(1))
        s = f"{value:.{decimals}E}"
        mantissa, exp = s.split("E")
        exp_val = int(exp)
        exp_fmt = sci.group(0)
        sign = "+" if exp_val >= 0 or "+" in exp_fmt else ""
        digits = len(re.search(r"0+", exp_fmt).group(0))
        return mantissa + exp_fmt[0] + sign + str(abs(exp_val)).zfill(digits)
    # 分离前后缀字面量与数字核心
    core_re = re.compile(r"[0#?,.]+")
    stripped = re.sub(r'"[^"]*"|\\.', lambda m: " " * len(m.group(0)), section)
    m = core_re.search(stripped)
    if not m:
        # 纯字面量段
        return _literals(section, value)
    start, end = m.span()
    prefix, core, suffix = section[:start], section[start:end], section[end:]
    # 千分位
    use_comma = "," in core
    core_clean = core.replace(",", "")
    # 缩放（末尾逗号）
    scale = 1
    while core_clean.endswith(","):
        scale *= 1000
        core_clean = core_clean[:-1]
    value = value / scale
    # 小数位
    dec = 0
    if "." in core_clean:
        dec_part = core_clean.split(".", 1)[1]
        dec = len(dec_part.replace("?", "0"))
    rounded = round(value, dec)
    if rounded == 0:
        rounded = abs(rounded)
    neg = rounded < 0
    absval = abs(rounded)
    int_part = int(absval)
    frac = absval - int_part
    int_str = str(int_part)
    # 整数占位
    int_fmt = core_clean.split(".")[0].replace("?", "0")
    min_digits = len(int_fmt.replace("#", "")) if int_fmt else 1
    zeros = int_fmt.count("0")
    if zeros:
        int_str = int_str.zfill(zeros)
    if use_comma:
        int_str = f"{int(int_str):,}"
    frac_str = ""
    if dec:
        frac_str = f"{frac:.{dec}f}"[2:]
    num_str = int_str + ("." + frac_str if dec else "")
    if neg and "-" not in prefix and "(" not in prefix:
        num_str = "-" + num_str
    return _literals(prefix, value) + num_str + _literals(suffix, value)


def _literals(text: str, value) -> str:
    out = []
    i, n = 0, len(text)
    while i < n:
        c = text[i]
        if c == '"':
            j = text.find('"', i + 1)
            out.append(text[i + 1:j])
            i = j + 1
            continue
        if c == "\\" and i + 1 < n:
            out.append(text[i + 1])
            i += 2
            continue
        if c == "_":
            out.append(" ")
            i += 2
            continue
        if c == "*":
            i += 2
            continue
        if c == "@":
            out.append(to_text(value))
            i += 1
            continue
        out.append(c)
        i += 1
    return "".join(out)


def format_value(value, fmt) -> str:
    """按 Excel 数字格式渲染显示文本。"""
    if is_error(value):
        return value.code
    if value is None:
        return ""
    if isinstance(fmt, int):
        fmt = BUILTIN.get(fmt, "General")
    fmt = fmt or "General"
    if isinstance(value, str):
        sections = _split_sections(fmt)
        text_sec = sections[3] if len(sections) > 3 else "@"
        return _literals(text_sec, value) if text_sec != "General" else value
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    sections = _split_sections(fmt)
    # 条件段优先
    for sec in sections[:2]:
        cm = _COND_RE.match(sec)
        if cm:
            op, num = cm.group(1), float(cm.group(2))
            ok = {"<": value < num, ">": value > num, "<=": value <= num,
                  ">=": value >= num, "=": value == num}[op]
            if ok:
                body = sec[cm.end():]
                return _render_date(value, body) if _is_date_format(body) else _render_number(value, body)
    if len(sections) == 1:
        sec = sections[0]
    elif len(sections) == 2:
        sec = sections[0] if value >= 0 else sections[1]
    else:
        sec = sections[0] if value > 0 else (sections[1] if value < 0 else sections[2])
    if _is_date_format(sec):
        return _render_date(value, sec)
    return _render_number(value, sec)
