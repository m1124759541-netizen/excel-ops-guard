#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""只读取数层（第 1 批 · Step 2 最小版）

把工作区 xlsx 读成稳定结构，全程只读，不写入任何单元格。

对应基准文件里记的两条坑：
1. 表头不写死行号 —— 按候选列名反查表头行，表格重构后仍能定位。
2. 公式缓存可能缺失 —— data_only=True 读到 None、而 data_only=False 同一格是公式，
   即判定「缓存缺失」，交给上层报 WARN 并提示需逐笔重算，不静默当 0。

用法：
    from loader import Book
    b = Book("/path/to.xlsx")
    sd = b.sheet("成员交付台账", candidates=["序号", "成员姓名"])
    sd.values("成员姓名")      # -> ['示例人员60', ...]
    b.kpi("成员交付台账", "在册总人数")   # -> (6.0, '6 人')
"""
from __future__ import annotations

import datetime
import os
import re
from typing import Iterable

import openpyxl
from openpyxl.utils import column_index_from_string

_HERE = os.path.dirname(os.path.abspath(__file__))
REPO_ROOT = os.path.dirname(_HERE)
BASE = os.environ.get("AIOPS_BASE", REPO_ROOT)
_RULES_OVERRIDE: str | None = os.environ.get("OPS_GUARD_RULES") or None


def set_rules_path(path: str | None) -> None:
    global _RULES_OVERRIDE
    _RULES_OVERRIDE = path


def resolve_rules_path(explicit: str | None = None) -> str:
    """按优先级解析 rules.yaml：显式参数 > 全局覆写/环境变量 > ../config/rules.yaml > ./rules.yaml。"""
    for cand in (
        explicit,
        _RULES_OVERRIDE,
        os.path.join(REPO_ROOT, "config", "rules.yaml"),
        os.path.join(_HERE, "rules.yaml"),
    ):
        if cand and os.path.isfile(cand):
            return cand
    return os.path.join(REPO_ROOT, "config", "rules.yaml")

# 表头里这些括号是「填写/自动」标注，归一化时剔除；(h)/(元)/(单元/h) 这类单位保留
ANNOT = {
    "填", "自动", "排期联动", "自动判定", "自动预警", "自动结论", "双端态度",
    "下拉归因", "按8h保底", "含复习", "自动含复习", "标准≤2m10s", "排期速查",
}

_WS = re.compile(r"\s+")
_BRACKET = re.compile(r"[（(]([^（）()]*)[）)]")


def norm(value) -> str:
    """表头/标签归一化：去空白、去填写类括号标注。"""
    if value is None:
        return ""
    s = _WS.sub("", str(value))
    s = _BRACKET.sub(lambda m: "" if m.group(1) in ANNOT else m.group(0), s)
    return s.strip()


def parse_number(value):
    """'6 人' / '105 h' / '1575 元' / 3.5 -> float；无法解析返回 None。"""
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    m = re.search(r"[-+]?\d+(?:\.\d+)?", str(value))
    return float(m.group()) if m else None


def parse_date(value):
    """日期列统一成 date；'2026-09-08 00:00:00' / datetime / None 都能吃。"""
    if value is None or value == "":
        return None
    if isinstance(value, datetime.datetime):
        return value.date()
    if isinstance(value, datetime.date):
        return value
    s = str(value).strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%Y/%m/%d"):
        try:
            return datetime.datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def _is_formula(v) -> bool:
    """是否为公式单元格。

    openpyxl 对普通公式返回以 "=" 开头的 str，
    对数组公式 / 共享公式返回 ArrayFormula 等对象——两者都要认，
    否则「公式在、缓存空」会被误判成「必填项为空」。
    """
    if isinstance(v, str):
        return v.startswith("=")
    return type(v).__name__ in ("ArrayFormula", "DataTableFormula")


# 公式里的单元格引用：F39 / $F$39 / T39。负向前瞻避免把 LOG10、TEXT 之类
# 函数名尾巴当成列号；行号是否等于当前行另判。
_REF_RE = re.compile(r"(?<![A-Z])\$?([A-Z]{1,2})\$?(\d+)")

# 「尚未开始」的状态列与标记：只有命中这些标记的行，才允许「输入空 → 输出空」
# 的豁免。新增同类表时在这里登记列名。非待体验行即使输入全空也照报，
# 因为那意味着漏填（用时/踩坑）或公式没重算。
PENDING_STATUS_COLS = ("SOP体验成功",)
PENDING_MARKS_STATUS = ("待体验",)


class SheetData:
    """一张表读成：归一化表头 + 行字典列表 + 表头行号 + 缓存缺失计数。"""

    def __init__(self, file: str, sheet: str, header_row: int, headers: list[str],
                 rows: list[dict], missing_cache: int,
                 row_nums: list[int] | None = None,
                 formula_blanks: set | None = None):
        self.file = file
        self.sheet = sheet
        self.header_row = header_row
        self.headers = headers
        self.rows = rows
        self.missing_cache = missing_cache
        self.row_nums = row_nums or []
        self.formula_blanks = formula_blanks or set()   # {(列名, Excel行号)}

    def has(self, name: str) -> bool:
        return name in self.headers

    def values(self, name: str) -> list:
        return [r.get(name) for r in self.rows]

    def present_values(self, name: str) -> list:
        return [r[name] for r in self.rows if r.get(name) not in (None, "")]

    def row_no(self, idx: int) -> int:
        """数据行在 Excel 里的真实行号（1-based），便于定位。"""
        if idx < len(self.row_nums):
            return self.row_nums[idx]
        return self.header_row + 1 + idx

    def is_formula_blank(self, col: str, row_no: int) -> bool:
        return (col, row_no) in self.formula_blanks

    def __len__(self):
        return len(self.rows)


class Book:
    """一个 xlsx 的只读句柄。表按需解析，解析结果缓存。"""

    def __init__(self, path: str):
        self.path = path
        self._cache: dict[str, SheetData] = {}
        self._wb_values = openpyxl.load_workbook(path, read_only=True, data_only=True)
        self._wb_formulas = openpyxl.load_workbook(path, read_only=True, data_only=False)

    # ---------- 基础 ----------
    @property
    def sheet_names(self) -> list[str]:
        return list(self._wb_values.sheetnames)

    def has_sheet(self, name: str) -> bool:
        return name in self._wb_values.sheetnames

    def close(self):
        for wb in (self._wb_values, self._wb_formulas):
            try:
                wb.close()
            except Exception:
                pass

    # ---------- 解析 ----------
    def _detect_header_row(self, sheet: str, candidates: Iterable[str],
                           max_scan: int = 12) -> int | None:
        ws = self._wb_values[sheet]
        wanted = {norm(c) for c in candidates}
        best_row, best_hit = None, 0
        for i, row in enumerate(
                ws.iter_rows(min_row=1, max_row=min(max_scan, ws.max_row), values_only=True), 1):
            names = {norm(c) for c in row if c is not None}
            hit = len(wanted & names)
            if hit > best_hit:
                best_row, best_hit = i, hit
        return best_row if best_hit else None

    def _count_missing_cache(self, sheet: str, header_row: int,
                             headers: list | None = None) -> int:
        """公式在、缓存空 → 计 1，但三类不算缺失：

        1. 表格下方的「预留行」——整行只有公式没有值，等新数据填；
        2. **「待体验」行**——状态列（`SOP体验成功`）仍是待体验时，
           用时/踩坑/课程包必然没填，派生公式输出空是设计如此；
        3. 待体验行里，公式的同行引用全为空（输入空 → 输出空）。

        **非待体验行一律不豁免**：已经到访/已判定却读出空公式，
        说明漏填用时或踩坑，或公式没重算——那正是要报的。
        """
        ws_v = self._wb_values[sheet]
        ws_f = self._wb_formulas[sheet]
        status_idx = 0
        name_idx = 0
        for i, h in enumerate(headers or [], 1):
            if h in PENDING_STATUS_COLS:
                status_idx = i
            if h in ("成员姓名", "成员姓名") and not name_idx:
                name_idx = i
        if status_idx == 0 and name_idx:
            # 没有「待体验」类状态列的表（如排期流水）改用姓名判定预排行：
            # 只排了日期、还没定成员的行，它的姓名类派生列（成员来源/生源归属）
            # 本来就该返回空，不是 WPS 没重算。必填检查会另行抓「有时长却无姓名」。
            pass
        miss = 0
        for offset, (rows_v, rows_f) in enumerate(zip(
                ws_v.iter_rows(min_row=header_row + 1, values_only=True),
                ws_f.iter_rows(min_row=header_row + 1, values_only=True))):
            if not any(x not in (None, "") for x in rows_v):
                continue                      # 预留行，跳过
            excel_row = header_row + 1 + offset
            pending = False
            if status_idx:
                sv = rows_v[status_idx - 1] if status_idx - 1 < len(rows_v) else None
                pending = any(m in str(sv or "") for m in PENDING_MARKS_STATUS)
            elif name_idx:
                # 无状态列的表：姓名为空即预排行（只排了日期、尚未定成员），
                # 派生列返回空属设计如此，不计缓存缺失
                if not (name_idx - 1 < len(rows_v) and rows_v[name_idx - 1]):
                    continue
            for col, (v, f) in enumerate(zip(rows_v, rows_f), 1):
                if v is None and _is_formula(f):
                    if pending and self._formula_inputs_blank(f, excel_row, rows_v):
                        continue              # 待体验 + 输入全空，输出空是必然
                    miss += 1
        return miss

    @staticmethod
    def _formula_inputs_blank(formula, excel_row: int, row_values) -> bool:
        """公式引用的同行单元格是否全为空。

        只认同行引用（A39 这类）。跨行/整列引用（M15:M45）一律不算，
        避免把真正需要重算的合计公式误判成「输入为空」。
        """
        text = getattr(formula, "text", formula)
        if not isinstance(text, str):
            return False
        refs = set()
        for m in _REF_RE.finditer(text):
            col, row = m.group(1), int(m.group(2))
            if row == excel_row:
                refs.add(col)
        if not refs:
            return False
        for col in refs:
            idx = column_index_from_string(col) - 1
            if idx >= len(row_values):
                return False              # 引用列不在读取范围，无法判空，不豁免
            if row_values[idx] not in (None, ""):
                return False                  # 只要有一个输入有值，就不豁免
        return True

    def sheet(self, name: str, candidates: Iterable[str]) -> SheetData | None:
        """按候选列名定位表头并读成 SheetData；表不存在或表头定位失败返回 None。"""
        if name in self._cache:
            return self._cache[name]
        if not self.has_sheet(name):
            return None
        header_row = self._detect_header_row(name, candidates)
        if header_row is None:
            return None

        ws = self._wb_values[name]
        raw_headers = list(next(ws.iter_rows(min_row=header_row, max_row=header_row,
                                             values_only=True)))
        headers = [norm(c) for c in raw_headers]

        ws_f = self._wb_formulas[name]
        rows: list[dict] = []
        row_nums: list[int] = []
        blanks: set = set()
        for offset, (raw, fraw) in enumerate(zip(
                ws.iter_rows(min_row=header_row + 1, values_only=True),
                ws_f.iter_rows(min_row=header_row + 1, values_only=True)), start=1):
            if not any(x not in (None, "") for x in raw):
                continue                      # 尾部空行
            excel_row = header_row + offset
            row = {}
            for i, h in enumerate(headers):
                if not h:
                    continue
                val = raw[i] if i < len(raw) else None
                row[h] = val
                if val is None:
                    fv = fraw[i] if i < len(fraw) else None
                    if _is_formula(fv):
                        blanks.add((h, excel_row))
            rows.append(row)
            row_nums.append(excel_row)

        sd = SheetData(self.path, name, header_row, headers, rows,
                       self._count_missing_cache(name, header_row, headers),
                       row_nums=row_nums, formula_blanks=blanks)
        self._cache[name] = sd
        return sd

    # ---------- KPI 横幅 ----------
    def kpi(self, sheet: str, label: str, max_scan: int = 8):
        """在表头上方的横幅区找标签，取正下方单元格。返回 (数值, 原文)。

        read_only 模式下没有 cell()，所以先把横幅区整块读成矩阵再按下标取值。
        """
        if not self.has_sheet(sheet):
            return None, None
        ws = self._wb_values[sheet]
        banner = list(ws.iter_rows(min_row=1, max_row=min(max_scan, ws.max_row),
                                   values_only=True))
        target = norm(label)
        for r, row in enumerate(banner):
            for c, cell in enumerate(row):
                if cell is None:
                    continue
                text = norm(cell)
                if (text == target or text.startswith(target)) and r + 1 < len(banner):
                    nxt = banner[r + 1]
                    below = nxt[c] if c < len(nxt) else None
                    return parse_number(below), below
        return None, None


def find_by_prefix(directory: str, prefixes: Iterable[str]) -> dict[str, str]:
    """周度报告包里 03 号文件在不同期叫「实训教练名单」或「实训导师管理台账」，按前缀找。"""
    found: dict[str, str] = {}
    if not os.path.isdir(directory):
        return found
    for fn in sorted(os.listdir(directory)):
        if not fn.lower().endswith((".xlsx", ".xls")) or fn.startswith("~$"):
            continue
        for p in prefixes:
            if fn.startswith(p):
                found.setdefault(p, os.path.join(directory, fn))
    return found
