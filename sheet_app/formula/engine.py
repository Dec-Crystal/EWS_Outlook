# -*- coding: utf-8 -*-
"""公式求值引擎：AST 求值 + 依赖图 + 增量拓扑重算 + 循环检测。

模型协议（由 model.py 实现）：
- get_cell(sheet, col, row) -> {'raw':..., 'formula':str|None, 'value':..., 'style':...} | None
- set_value(sheet, col, row, value)
- resolve_name(name) -> (sheet, col, row) | (sheet, c1, r1, c2, r2) | None
- sheet_names() -> list
- max_row(sheet), max_col(sheet)
"""
from __future__ import annotations

import logging
from datetime import datetime

from .errors import ExcelError, err, is_error, arith, compare_values, to_number, to_text
from .parser import parse, collect_refs, parse_a1, col_to_num, num_to_col
from . import functions as F

log = logging.getLogger("pyexcel.engine")

MAX_ROW = 1048576
MAX_COL = 16384


class EvalContext:
    """传给需要运行时信息的函数（ROW/INDIRECT/OFFSET 等）。"""

    def __init__(self, engine, sheet, col, row):
        self.engine = engine
        self.sheet = sheet
        self.current_cell = (col, row)

    def now(self):
        return datetime.now()

    def _resolve_ref(self, ref):
        if isinstance(ref, tuple):
            return ref
        return (self.sheet, self.current_cell[0], self.current_cell[1])

    def ref_row(self, ref):
        r = self._resolve_ref(ref)
        return r[2]

    def ref_col(self, ref):
        r = self._resolve_ref(ref)
        return r[1]

    def offset(self, ref, rows, cols, height, width):
        sheet, c, r = self._resolve_ref(ref)
        nc, nr = c + cols, r + rows
        if nc < 1 or nr < 1:
            raise err("REF")
        if height is None and width is None:
            return self.engine.cell_value(sheet, nc, nr)
        h = height or 1
        w = width or 1
        return self.engine.range_values(sheet, nc, nr, nc + w - 1, nr + h - 1)

    def indirect(self, text):
        sheet, a1 = self.sheet, text
        if "!" in text:
            sheet, a1 = text.rsplit("!", 1)
            sheet = sheet.strip("'")
        if ":" in a1:
            a, b = a1.split(":", 1)
            c1, r1 = parse_a1(a.replace("$", ""))
            c2, r2 = parse_a1(b.replace("$", ""))
            return self.engine.range_values(sheet, c1 or 1, r1 or 1,
                                            c2 or self.engine.model.max_col(sheet),
                                            r2 or self.engine.model.max_row(sheet))
        pos = parse_a1(a1.replace("$", ""))
        if pos is None or pos[0] is None or pos[1] is None:
            raise err("REF")
        return self.engine.cell_value(sheet, pos[0], pos[1])

    def formula_text(self, ref):
        sheet, c, r = self._resolve_ref(ref)
        cell = self.engine.model.get_cell(sheet, c, r)
        if cell and cell.get("formula"):
            return "=" + cell["formula"]
        raise err("NA")

    def cell_info(self, info_type, ref):
        sheet, c, r = self._resolve_ref(ref)
        cell = self.engine.model.get_cell(sheet, c, r) or {}
        if info_type == "address":
            return f"${num_to_col(c)}${r}"
        if info_type == "col":
            return c
        if info_type == "row":
            return r
        if info_type == "filename":
            return self.engine.model.workbook_name or ""
        if info_type == "contents":
            return cell.get("value")
        if info_type == "type":
            v = cell.get("value")
            return "b" if v is None else ("v" if isinstance(v, (int, float)) else "l")
        return ""

    def sheet_index(self, ref):
        names = self.engine.model.sheet_names()
        if ref is None:
            return names.index(self.sheet) + 1 if self.sheet in names else 1
        return 1

    def sheet_count(self):
        return len(self.engine.model.sheet_names())


class FormulaEngine:
    def __init__(self, model):
        self.model = model
        self.deps: dict = {}        # cell -> set(precedent cells)
        self.rdeps: dict = {}       # cell -> set(dependent cells)
        self.asts: dict = {}        # cell -> AST
        self.custom_functions: dict = {}
        self._calculating = False

    # ------------------------------------------------------------ 注册
    def register_function(self, name, fn):
        self.custom_functions[name.upper()] = fn
        F.FUNCS[name.upper()] = fn

    def key(self, sheet, col, row):
        return (sheet, col, row)

    # ------------------------------------------------------------ 公式登记
    def set_formula(self, sheet, col, row, formula_text):
        """登记/更新公式，建立依赖边。formula_text 不含前导 =。"""
        k = self.key(sheet, col, row)
        self._remove_deps(k)
        if not formula_text:
            self.asts.pop(k, None)
            return None
        try:
            ast = parse(formula_text)
        except (ValueError, ExcelError) as exc:
            self.asts[k] = None
            self.model.set_value(sheet, col, row, err("VALUE"))
            return str(exc)
        self.asts[k] = ast
        precedents = self._expand_refs(ast, sheet)
        self.deps[k] = precedents
        for p in precedents:
            self.rdeps.setdefault(p, set()).add(k)
        return None

    def remove_formula(self, sheet, col, row):
        k = self.key(sheet, col, row)
        self._remove_deps(k)
        self.asts.pop(k, None)

    def _remove_deps(self, k):
        for p in self.deps.pop(k, set()):
            s = self.rdeps.get(p)
            if s:
                s.discard(k)
                if not s:
                    del self.rdeps[p]

    def _expand_refs(self, ast, default_sheet):
        """把 AST 中的引用/区域/名称展开为具体单元格集合（区域裁剪到已用范围）。"""
        info = collect_refs(ast)
        out = set()
        for sheet, a1 in info["refs"]:
            pos = parse_a1(a1.replace("$", ""))
            if pos is None:
                continue
            c, r = pos
            sh = sheet or default_sheet
            if c is None:  # 整行
                mc = max(1, self.model.max_col(sh))
                for cc in range(1, mc + 1):
                    out.add(self.key(sh, cc, r))
            elif r is None:  # 整列
                mr = max(1, self.model.max_row(sh))
                for rr in range(1, mr + 1):
                    out.add(self.key(sh, c, rr))
            else:
                out.add(self.key(sh, c, r))
        for sheet, a1, b1 in info["ranges"]:
            sh = sheet or default_sheet
            c1, r1 = parse_a1(a1.replace("$", ""))
            c2, r2 = parse_a1(b1.replace("$", ""))
            c1 = c1 or 1
            r1 = r1 or 1
            c2 = c2 or max(1, self.model.max_col(sh))
            r2 = r2 or max(1, self.model.max_row(sh))
            c1, c2 = min(c1, c2), max(c1, c2)
            r1, r2 = min(r1, r2), max(r1, r2)
            # 裁剪到已用范围，避免整列引用展开百万行
            c2 = min(c2, max(c1, self.model.max_col(sh)))
            r2 = min(r2, max(r1, self.model.max_row(sh)))
            for rr in range(r1, r2 + 1):
                for cc in range(c1, c2 + 1):
                    out.add(self.key(sh, cc, rr))
        for name in info["names"]:
            target = self.model.resolve_name(name)
            if target is None:
                continue
            if len(target) == 3:
                out.add(self.key(*target))
            else:
                sh, c1, r1, c2, r2 = target
                for rr in range(r1, r2 + 1):
                    for cc in range(c1, c2 + 1):
                        out.add(self.key(sh, cc, rr))
        return out

    # ------------------------------------------------------------ 求值
    def cell_value(self, sheet, col, row):
        cell = self.model.get_cell(sheet, col, row)
        if cell is None:
            return None
        return cell.get("value")

    def range_values(self, sheet, c1, r1, c2, r2):
        return [[self.cell_value(sheet, c, r) for c in range(c1, c2 + 1)]
                for r in range(r1, r2 + 1)]

    def evaluate(self, ast, sheet, col, row):
        ctx = EvalContext(self, sheet, col, row)
        try:
            return self._eval(ast, sheet, col, row, ctx)
        except ExcelError as e:
            return e
        except RecursionError:
            return err("CIRCULAR")
        except Exception as exc:
            log.debug("求值异常: %s", exc)
            return err("VALUE")

    def _eval(self, node, sheet, col, row, ctx):
        kind = node[0]
        if kind == "lit":
            return node[1]
        if kind == "err":
            return node[1]
        if kind == "ref":
            sh, a1 = node[1] or sheet, node[2]
            pos = parse_a1(a1.replace("$", ""))
            if pos is None or pos[0] is None or pos[1] is None:
                # 整行/整列单引用 → 区域
                c, r = pos if pos else (None, None)
                if c is None and r is None:
                    raise err("REF")
                if c is None:
                    return self.range_values(sh, 1, r, max(1, self.model.max_col(sh)), r)
                return self.range_values(sh, c, 1, c, max(1, self.model.max_row(sh)))
            return self.cell_value(sh, pos[0], pos[1])
        if kind == "range":
            sh = node[1] or sheet
            c1, r1 = parse_a1(node[2].replace("$", ""))
            c2, r2 = parse_a1(node[3].replace("$", ""))
            c1 = c1 or 1
            r1 = r1 or 1
            c2 = c2 or max(1, self.model.max_col(sh))
            r2 = r2 or max(1, self.model.max_row(sh))
            return self.range_values(sh, min(c1, c2), min(r1, r2), max(c1, c2), max(r1, r2))
        if kind == "name":
            target = self.model.resolve_name(node[1])
            if target is None:
                raise err("NAME")
            if len(target) == 3:
                return self.cell_value(*target)
            sh, c1, r1, c2, r2 = target
            return self.range_values(sh, c1, r1, c2, r2)
        if kind == "bin":
            op = node[1]
            if op == "&":
                l = self._eval(node[2], sheet, col, row, ctx)
                r = self._eval(node[3], sheet, col, row, ctx)
                return arith("&", l, r)
            l = self._eval(node[2], sheet, col, row, ctx)
            r = self._eval(node[3], sheet, col, row, ctx)
            if op in ("=", "<>", "<", ">", "<=", ">="):
                if is_error(l):
                    return l
                if is_error(r):
                    return r
                cmp = compare_values(l, r)
                return {"=": cmp == 0, "<>": cmp != 0, "<": cmp < 0,
                        ">": cmp > 0, "<=": cmp <= 0, ">=": cmp >= 0}[op]
            return arith(op, l, r)
        if kind == "un":
            v = self._eval(node[2], sheet, col, row, ctx)
            if node[1] == "-":
                return arith("-", 0, v)
            return v
        if kind == "pct":
            v = self._eval(node[1], sheet, col, row, ctx)
            return arith("/", v, 100)
        if kind == "array":
            return [[self._eval(a, sheet, col, row, ctx) for a in r] for r in node[1]]
        if kind == "call":
            name, args = node[1], node[2]
            # 短路函数：IF/IFERROR/IFNA/AND/OR 需特殊处理参数求值
            if name == "IF":
                cond = self._eval(args[0], sheet, col, row, ctx)
                if is_error(cond):
                    return cond
                from .errors import truthy
                try:
                    branch = truthy(cond)
                except ExcelError as e:
                    return e
                idx = 1 if branch else (2 if len(args) > 2 else None)
                if idx is None:
                    return False
                return self._eval(args[idx], sheet, col, row, ctx)
            if name in ("IFERROR", "IFNA"):
                v = self._eval(args[0], sheet, col, row, ctx)
                if is_error(v) and (name == "IFERROR" or v.code == "#N/A"):
                    return self._eval(args[1], sheet, col, row, ctx)
                return v
            evaled = [self._eval(a, sheet, col, row, ctx) for a in args]
            if name in self.custom_functions:
                try:
                    return self.custom_functions[name](*evaled)
                except ExcelError as e:
                    return e
                except Exception:
                    return err("VALUE")
            return F.call_function(name, evaled, ctx)
        raise err("VALUE")

    # ------------------------------------------------------------ 重算
    def recalc(self, changed_keys=None, full=False):
        """增量重算：从变更单元格出发，拓扑排序下游公式。"""
        if full or changed_keys is None:
            targets = set(self.asts.keys())
        else:
            # 变更单元格自身（若是公式）+ 所有下游依赖
            targets = {k for k in changed_keys if k in self.asts}
            stack = list(changed_keys)
            while stack:
                k = stack.pop()
                for dep in self.rdeps.get(k, set()):
                    if dep not in targets:
                        targets.add(dep)
                        stack.append(dep)
            targets = {k for k in targets if k in self.asts}
        if not targets:
            return 0
        order = self._topo_sort(targets)
        count = 0
        for k in order:
            sheet, col, row = k
            ast = self.asts.get(k)
            if ast is None:
                continue
            value = self.evaluate(ast, sheet, col, row)
            self.model.set_value(sheet, col, row, value)
            count += 1
        return count

    def _topo_sort(self, targets):
        """Kahn 拓扑排序；环内节点标记 #CIRCULAR!。"""
        indeg = {k: 0 for k in targets}
        for k in targets:
            for p in self.deps.get(k, set()):
                if p in targets:
                    indeg[k] += 1
        queue = [k for k, d in indeg.items() if d == 0]
        order = []
        while queue:
            k = queue.pop()
            order.append(k)
            for dep in self.rdeps.get(k, set()):
                if dep in indeg:
                    indeg[dep] -= 1
                    if indeg[dep] == 0:
                        queue.append(dep)
        if len(order) < len(targets):
            cycle = [k for k in targets if k not in set(order)]
            for k in cycle:
                sheet, col, row = k
                self.model.set_value(sheet, col, row, err("CIRCULAR"))
            order.extend(cycle)
        return order

    def rebuild_all(self):
        """重新登记所有公式（加载文件后调用）。"""
        self.deps.clear()
        self.rdeps.clear()
        self.asts.clear()
        for sheet, col, row, formula in self.model.iter_formulas():
            self.set_formula(sheet, col, row, formula)
        self.recalc(full=True)
