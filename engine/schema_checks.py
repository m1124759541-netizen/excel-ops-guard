#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""结构断言（第 1 批 · Step 3）

只做「表还长得对不对、数还填得对不对」，不做口径计算与勾稽（那是 Step 4）。
判准来源：
  - 必需列 / 枚举 / 数值域：以 2026-11 现状为准实测校准，不是猜的
  - 应学单元数 = 课程包标准单元数：参数字典 反查
  - 导师酬金率 15 元/h：现状实测，若调价改 RATE_HOUR
所有断言只读，不改任何单元格。
"""
from __future__ import annotations

import datetime
import os
import re

from loader import Book, find_by_prefix, norm, parse_date, parse_number

# ---- 业务常量（数值口径统一从 rules.yaml 读，代码里只留兜底）----
def _load_std_speed() -> dict:
    """体验档位 → 每节单元数，取自 rules.yaml 的 logic_assertions.speed_tiers。

    为什么不读《参数字典》：断言是校验数据用的尺子，尺子不能由被校验对象定义。
    若从参数字典读，它一旦被改错，断言会跟着错、永远查不出来。这里读独立的
    rules.yaml，再由 AIOPS-050 反向校验参数字典的「标准速度(单元/节)」，形成闭环。
    """
    fallback = {"10 分钟": 224, "12 分钟": 196, "14 分钟": 168,
                "16 分钟": 140, "18 分钟": 112}
    try:
        import yaml
        from loader import resolve_rules_path
        path = resolve_rules_path()
        with open(path, encoding="utf8") as f:
            cfg = yaml.safe_load(f)
        tiers = cfg["logic_assertions"]["speed_tiers"]["tiers"]
        got = {"%d 分钟" % int(t["max_min"]): int(t["words_per_lesson"]) for t in tiers}
        return got if got else fallback
    except Exception:
        return fallback


def _load_rate_hour() -> float:
    """实训教练导师酬金单价，取自 rules.yaml；读不到用 15.0 兜底。"""
    try:
        import yaml
        from loader import resolve_rules_path
        path = resolve_rules_path()
        with open(path, encoding="utf8") as f:
            cfg = yaml.safe_load(f)
        return float(cfg["logic_assertions"]["rate_hour_yuan"])
    except Exception:
        return 15.0


def _load_word_books() -> dict:
    """课程包代码 → 标准单元数，取自 rules.yaml 的 logic_assertions.word_books。

    这是 AIOPS-045 的尺子。不再用《参数字典》当标准：参数字典本身是被校验对象，
    让它反过来验在读表，等于同源自证 —— 它错，断言跟着错，永远查不出来。
    """
    try:
        import yaml
        from loader import resolve_rules_path
        path = resolve_rules_path()
        with open(path, encoding="utf8") as f:
            cfg = yaml.safe_load(f)
        books = cfg["logic_assertions"]["word_books"]
        return {k: int(v["words"]) for k, v in books.items() if not k.startswith("_")}
    except Exception:
        return {}


def _load_book_days() -> dict:
    """课程包代码 → 内部标准工期天数，取自 rules.yaml，用于反向校验参数字典 Q 列。"""
    try:
        import yaml
        from loader import resolve_rules_path
        path = resolve_rules_path()
        with open(path, encoding="utf8") as f:
            cfg = yaml.safe_load(f)
        books = cfg["logic_assertions"]["word_books"]
        return {k: int(v["days"]) for k, v in books.items() if not k.startswith("_")}
    except Exception:
        return {}


RATE_HOUR = _load_rate_hour()
WEEKDAYS = "一二三四五六日"
STD_SPEED = _load_std_speed()
ENUM_CAMPUS = ["华东分部", "华南分部"]
ENUM_DORM = ["周末集中", "每日跟练"]
ENUM_SOURCE_OWNER = ["本校在册", "本校其他", "外校支援(不计费)"]
ENUM_COURSE = ["新课", "复习", "阶段复盘"]
ENUM_SIGN = ["是", "否", "待定"]

# ---- 必需列（归一化后的名字）----
REQUIRED = {
    "成员交付台账": ["序号", "分部", "成员姓名", "岗位档位", "学习模式", "报名课程包", "应学单元数",
                     "开始上课日", "原定结课日", "体验档位", "每周计划(h)", "已学单元数",
                     "真实预计结课", "工期状态判定"],
    "排期与用量流水": ["日期", "年月", "星期", "开始时间", "时长h", "成员姓名", "成员来源",
                       "上课实训教练", "课程类型", "完课状态", "生源归属", "实训教练导师酬金"],
    "月度看板": ["成员姓名", "生源归属"],
    "体验与跟单中枢": ["序号", "分部", "体验日期", "成员姓名", "用时MIN", "踩坑数",
                       "SOP体验成功", "推荐课程包", "是否成交"],
    "实训教练档案与排班库": ["序号", "实训教练姓名", "状态与流向分类", "当前驻点分部"],
    "实训教练排班与能力库": ["序号", "实训教练姓名", "状态与流向分类", "当前驻点分部"],
    "实训导师管理台账": ["序号", "实训教练姓名", "状态与流向分类", "当前驻点分部"],
}
HEADER_CANDIDATES = {
    "成员交付台账": ["序号", "成员姓名", "分部"],
    "历史遗留成员台账": ["序号", "成员姓名", "分部"],
    "排期与用量流水": ["日期", "成员姓名", "时长h"],
    "月度看板": ["成员姓名", "生源归属"],
    "参数字典": ["课程包代码", "标准单元数"],
    "体验与跟单中枢": ["序号", "成员姓名", "体验日期"],
    "实训教练档案与排班库": ["序号", "实训教练姓名"],
    "实训教练排班与能力库": ["序号", "实训教练姓名"],
    "实训导师管理台账": ["序号", "实训教练姓名"],
}


class Issue:
    __slots__ = ("level", "code", "target", "where", "message", "hint")

    def __init__(self, level, code, target, where, message, hint=""):
        self.level = level
        self.code = code
        self.target = target
        self.where = where
        self.message = message
        self.hint = hint

    def as_dict(self):
        return {"level": self.level, "code": self.code, "target": self.target,
                "where": self.where, "message": self.message, "hint": self.hint}


class Checker:
    """收集断言结果。同一 code+where 只记一次，避免刷屏。"""

    MAX_PER_CHECK = 6

    def __init__(self, target: str):
        self.target = target
        self.issues: list[Issue] = []
        self._seen: set[tuple[str, str]] = set()
        self._count: dict[str, int] = {}
        self.skipped: dict[str, str] = {}

    def skip(self, code: str, label: str, reason: str):
        """断言因取数缺失跑不了 —— 必须留痕，否则就是「沉默通过」。"""
        self.skipped.setdefault(code, f"{label}：{reason}")

    def add(self, level, code, where, message, hint=""):
        key = (code, where)
        if key in self._seen:
            return
        self._seen.add(key)
        # ERROR 永不静默截断，避免漏报阻断级错误；仅对 WARN/INFO 做同码限流
        if level != "ERROR" and self._count.get(code, 0) >= self.MAX_PER_CHECK:
            self._count[code] += 1
            return
        self._count[code] = self._count.get(code, 0) + 1
        self.issues.append(Issue(level, code, self.target, where, message, hint))

    def overflow(self, code, label):
        n = self._count.get(code, 0)
        if n > self.MAX_PER_CHECK:
            self.issues.append(Issue("WARN", code, self.target, "",
                                     f"{label}：另有 {n - self.MAX_PER_CHECK} 处同类问题未逐条列出",
                                     "完整清单可用 --all 参数重跑"))


def _iter(sd, cols):
    """按 Excel 真实行号逐行产出 (行号, dict)。"""
    for i, row in enumerate(sd.rows):
        yield sd.row_no(i), row


def _num(v):
    return parse_number(v)


def _is_total_row(r: dict, key_cols=("日期", "成员姓名")) -> bool:
    """表尾合计行：没有任何记录标识（日期/姓名），但有数值。

    流水表末尾有一行只填了「实训教练导师酬金」合计（2026-11 实测为 1560），
    若按普通数据行处理会同时造成「必填为空」误报与「横幅≠明细行数」误报。
    只认「标识列全空 + 至少一个非空值」，不用文字「合计」做判据——
    该行没有写「合计」字样。整行全空的行不会进来（loader 已裁掉尾空行）。
    """
    if any(str(r.get(c) or "").strip() for c in key_cols):
        return False
    return any(v not in (None, "") for v in r.values())


# ---------------------------------------------------------------- 文件层
def check_files(chk: Checker, files: dict[str, str], required_prefix=("01", "02")):
    for p in required_prefix:
        if p not in files:
            chk.add("ERROR", "AIOPS-001", f"文件前缀 {p}_", f"缺少 {p}_ 开头的文件",
                    "检查该期周度报告包是否拷贝完整")
        elif not os.path.exists(files[p]):
            chk.add("ERROR", "AIOPS-001", files[p], "文件路径不存在", "确认文件是否被移动或改名")
        elif os.path.getsize(files[p]) == 0:
            chk.add("ERROR", "AIOPS-001", files[p], "文件大小为 0", "从备份恢复")


def _open(chk: Checker, path: str, label: str):
    """打不开就说清楚，别抛异常把整轮检查带崩。"""
    if not os.path.exists(path):
        chk.add("ERROR", "AIOPS-001", label, "文件不存在", "确认是否被移动、改名或未拷贝")
        return None
    try:
        return Book(path)
    except Exception as e:
        chk.add("ERROR", "AIOPS-001", label, f"文件无法打开：{type(e).__name__}",
                "文件可能损坏、正被 WPS 占用，或不是真正的 xlsx")
        return None


# ---------------------------------------------------------------- 单表结构
def _is_legacy(book: Book, modern_sheet: str) -> bool:
    """重构前的包是「华东分部 / 华南分部」分分部宽表，和现行结构不是一套东西。"""
    return modern_sheet not in book.sheet_names and any("分部" in s for s in book.sheet_names)


def check_sheet_shape(chk: Checker, book: Book, sheet: str) -> object | None:
    if book is None:
        chk.skip("AIOPS-002", sheet, "文件未打开")
        return None
    if not book.has_sheet(sheet):
        if _is_legacy(book, sheet):
            return None            # 旧结构整体跳过，文件层已报过一条 INFO
        chk.add("WARN", "AIOPS-002", f"{os.path.basename(book.path)}::{sheet}",
                "该期无此表，已跳过（不是错误）", "老版本表结构不同，批次 1 只覆盖现行结构")
        return None

    sd = book.sheet(sheet, candidates=HEADER_CANDIDATES[sheet])
    if sd is None:
        chk.add("ERROR", "AIOPS-003", f"{os.path.basename(book.path)}::{sheet}",
                "表头行定位失败（前 12 行找不到候选列名）",
                "表格可能被整体重构；用 HEADER_CANDIDATES 补新列名")
        return None

    for col in REQUIRED.get(sheet, []):
        if not sd.has(col):
            # 历史周度报告包兼容旧列名「踩坑数」（现用表 C-06 已裁决统一为「踩坑数」）
            if col == "踩坑数" and chk.target != "现用三表" and sd.has("踩坑数"):
                continue
            chk.add("ERROR", "AIOPS-004", f"{os.path.basename(book.path)}::{sheet}",
                    f"必需列缺失：{col}", "列名被改或列被删；改回原名或同步更新 REQUIRED")

    if len(sd) == 0:
        chk.add("ERROR", "AIOPS-005", f"{os.path.basename(book.path)}::{sheet}",
                "数据区为空", "确认是否漏填")
    if sd.missing_cache:
        chk.add("WARN", "AIOPS-010", f"{os.path.basename(book.path)}::{sheet}",
                f"{sd.missing_cache} 个公式单元格缓存为空（WPS 未重算）",
                "口径断言须走逐笔重算，不可把 None 当 0")
    return sd


# ---------------------------------------------------------------- 唯一性 / 必填
def check_unique(chk: Checker, sd, cols: list[str], label: str):
    if sd is None or any(not sd.has(c) for c in cols):
        return
    seen: dict[tuple, int] = {}
    for row_no, r in _iter(sd, cols):
        raw = tuple(r.get(c) for c in cols)
        # 全空行跳过：先把 None 判掉，否则 str(None)="None" 会被当成有效值而报重复
        if all(v in (None, "") for v in raw):
            continue
        key = tuple(str(v).strip() for v in raw)
        if not any(k and k != "None" for k in key):
            continue
        if key in seen:
            chk.add("ERROR", "AIOPS-020", f"{sd.sheet}::行{row_no}",
                    f"{label}重复：{key}（首次出现在行 {seen[key]}）",
                    "同一条记录被录入两次，会导致汇总翻倍")
        else:
            seen[key] = row_no


def check_required_values(chk: Checker, sd, cols: list[str], skip_total=False,
                          skip_if_all_blank: tuple = ()):
    """必填项非空。

    `skip_if_all_blank` 给「预排行」留口子：流水表允许先排日期、后定成员，
    这类行只有日期，成员/时长/实训教练全空。指定的这几列全空即整行跳过；
    只要填了其中任意一项（比如填了时长却没填成员），仍然照报。
    """
    if sd is None:
        return
    for col in cols:
        if not sd.has(col):
            continue
        for row_no, r in _iter(sd, cols):
            if skip_total and _is_total_row(r):
                continue
            if skip_if_all_blank and all(r.get(x) in (None, "") for x in skip_if_all_blank):
                continue
            if r.get(col) in (None, ""):
                if sd.is_formula_blank(col, row_no):
                    chk.add("WARN", "AIOPS-010", f"{sd.sheet}::行{row_no}::{col}",
                            "公式单元格无缓存值，读出来是空的",
                            "WPS 保存时未重算；口径断言会走逐笔重算，但此列须先重算")
                    continue
                chk.add("ERROR", "AIOPS-021", f"{sd.sheet}::行{row_no}::{col}",
                        "必填项为空", "空值会让公式与汇总静默算错")


# ---------------------------------------------------------------- 枚举
def check_enum(chk: Checker, sd, col: str, allowed: list[str], level="ERROR"):
    if sd is None or not sd.has(col):
        return
    for row_no, r in _iter(sd, [col]):
        v = r.get(col)
        if v in (None, ""):
            continue
        if str(v).strip() not in allowed:
            chk.add(level, "AIOPS-030", f"{sd.sheet}::行{row_no}::{col}",
                    f"枚举越界：「{v}」不在 {allowed}",
                    "下拉值被手工覆盖会导致统计口径漏算")


# ---------------------------------------------------------------- 数值 / 日期
def check_number(chk: Checker, sd, col: str, lo=None, hi=None,
                 multiple=None, integer=False, level="ERROR"):
    if sd is None or not sd.has(col):
        return
    for row_no, r in _iter(sd, [col]):
        v = r.get(col)
        if v in (None, ""):
            continue
        n = _num(v)
        if n is None:
            chk.add(level, "AIOPS-050", f"{sd.sheet}::行{row_no}::{col}",
                    f"无法解析为数值：「{v}」", "该列应为纯数字")
            continue
        if integer and abs(n - round(n)) > 1e-9:
            chk.add(level, "AIOPS-050", f"{sd.sheet}::行{row_no}::{col}",
                    f"应为整数，实际 {n}", "")
        if lo is not None and n < lo:
            chk.add(level, "AIOPS-050", f"{sd.sheet}::行{row_no}::{col}",
                    f"低于下限 {lo}：{n}", "")
        if hi is not None and n > hi:
            chk.add(level, "AIOPS-050", f"{sd.sheet}::行{row_no}::{col}",
                    f"高于上限 {hi}：{n}", "")
        if multiple and abs((n / multiple) - round(n / multiple)) > 1e-9:
            chk.add(level, "AIOPS-050", f"{sd.sheet}::行{row_no}::{col}",
                    f"不是 {multiple} 的整数倍：{n}", "")


def check_date(chk: Checker, sd, col: str, lo=None, hi=None, level="ERROR"):
    if sd is None or not sd.has(col):
        return
    for row_no, r in _iter(sd, [col]):
        d = parse_date(r.get(col))
        if d is None:
            if r.get(col) not in (None, ""):
                chk.add(level, "AIOPS-060", f"{sd.sheet}::行{row_no}::{col}",
                        f"日期无法解析：「{r.get(col)}」", "统一用 YYYY-MM-DD")
            continue
        if lo and d < lo:
            chk.add(level, "AIOPS-060", f"{sd.sheet}::行{row_no}::{col}",
                    f"日期早于允许范围：{d}", "")
        if hi and d > hi:
            chk.add(level, "AIOPS-060", f"{sd.sheet}::行{row_no}::{col}",
                    f"日期晚于允许范围：{d}", "")


# ---------------------------------------------------------------- 交叉断言
BOOKING_HORIZON_DAYS = 60


def check_booking_date(chk: Checker, sd, col: str):
    """预约类日期（体验日期 / 开始上课日）：允许未来，但不得超过今天+60 天。

    口径见 rules.yaml C-05（2026-11-19 裁决）：
      · ≤ 今天           → 不报
      · (今天, 今天+60]  → INFO，属「待到访预约 / 预排开课」，正常业务
      · > 今天+60        → ERROR，多半是年份写错

    旧逻辑一律要求 ≤ 今天，导致合法预排每期都刷 ERROR（体验表行39 即为此），
    长期假阳性会削弱阻断机制的可信度。
    """
    if sd is None or not sd.has(col):
        return
    today = datetime.date.today()
    limit = today + datetime.timedelta(days=BOOKING_HORIZON_DAYS)
    for row_no, r in _iter(sd, [col]):
        raw = r.get(col)
        if raw in (None, ""):
            continue
        d = parse_date(raw)
        if d is None:
            chk.add("ERROR", "AIOPS-060", f"{sd.sheet}::行{row_no}::{col}",
                    f"日期无法解析：「{raw}」", "统一用 YYYY-MM-DD")
            continue
        if d > limit:
            chk.add("ERROR", "AIOPS-060", f"{sd.sheet}::行{row_no}::{col}",
                    f"日期超出预约上限（今天+{BOOKING_HORIZON_DAYS} 天）：{d}",
                    "核对是否写错年份；预排上限见 rules.yaml C-05")
        elif d > today:
            chk.add("INFO", "AIOPS-060", f"{sd.sheet}::行{row_no}::{col}",
                    f"预排日期：{d}（距今 {(d - today).days} 天）",
                    "属待到访预约/预排开课，不计错误")


def check_word_bank_match(chk: Checker, read_sd, dict_sd):
    """应学单元数 必须等于 参数字典 里该课程包的标准单元数。"""
    if read_sd is None or dict_sd is None:
        chk.skip("AIOPS-045", "应学单元数对课程包", "缺在读表或参数字典")
        return
    if not (read_sd.has("报名课程包") and read_sd.has("应学单元数")):
        chk.skip("AIOPS-045", "应学单元数对课程包", "缺报名课程包或应学单元数列")
        return
    # 尺子取自 rules.yaml（独立配置），不取参数字典——参数字典是被校验对象
    std: dict[str, float] = dict(_load_word_books())
    if not std:
        # rules.yaml 读不到才回退参数字典，并明确标注这次比对不可信
        for r in dict_sd.rows:
            code, words = r.get("课程包代码"), _num(r.get("标准单元数"))
            if code and words:
                std[str(code).strip()] = words
        chk.add("WARN", "AIOPS-045", "rules.yaml",
                "未读到 word_books，已回退用参数字典自身当标准（本次比对不可信）",
                "检查 rules.yaml 的 logic_assertions.word_books")
    if not std:
        chk.skip("AIOPS-045", "应学单元数对课程包", "两处都读不到课程包标准单元数")
        return
    blank = 0
    for row_no, r in _iter(read_sd, ["报名课程包", "应学单元数"]):
        code, words = r.get("报名课程包"), _num(r.get("应学单元数"))
        if not code:
            continue
        if words is None:
            blank += 1          # 应学单元数是公式且缓存为空，无法比对
            continue
        expect = std.get(str(code).strip())
        if expect is None:
            chk.add("ERROR", "AIOPS-045", f"成员交付台账::行{row_no}::报名课程包",
                    f"课程包「{code}」不在参数字典", "新增课程包要先维护参数字典")
        elif abs(expect - words) > 0.5:
            chk.add("ERROR", "AIOPS-045", f"成员交付台账::行{row_no}::应学单元数",
                    f"应学单元数 {words:.0f} ≠ 课程包 {code} 标准 {expect:.0f}",
                    "课时公式的分母错了，后面节数全错")
    if blank:
        chk.skip("AIOPS-045", "应学单元数对课程包", f"{blank} 行应学单元数为空（公式无缓存）")


def check_progress(chk: Checker, read_sd, dict_sd):
    """已学 ≤ 应学。应学单元数为空时回退查参数字典，不因公式无缓存而放过。"""
    if read_sd is None or not read_sd.has("已学单元数"):
        chk.skip("AIOPS-050", "已学≤应学", "缺在读表或已学列")
        return
    std: dict[str, float] = dict(_load_word_books())
    if not std and dict_sd is not None and dict_sd.has("课程包代码"):
        for r in dict_sd.rows:      # 兜底：rules.yaml 不可用时才用参数字典
            code, words = r.get("课程包代码"), _num(r.get("标准单元数"))
            if code and words:
                std[str(code).strip()] = words
    checked = 0
    for row_no, r in _iter(read_sd, ["已学单元数", "应学单元数", "报名课程包"]):
        done = _num(r.get("已学单元数"))
        total = _num(r.get("应学单元数"))
        if total is None:
            total = std.get(str(r.get("报名课程包") or "").strip())
        if done is None or total is None:
            continue
        checked += 1
        if done > total + 1e-9:
            chk.add("ERROR", "AIOPS-050", f"成员交付台账::行{row_no}::已学单元数",
                    f"已学 {done:.0f} 超过应学 {total:.0f}", "进度会大于 100%")
    if not checked:
        chk.skip("AIOPS-050", "已学≤应学", "没有可比对的行")


def check_decision_maker_arrival(chk: Checker, sd):
    """已体验（判定非待体验）却未记录决策人到场 → WARN。

    口径见规范基准「汇报口径」：决策人到场是转化归因的核心变量。
    留空或填「未记录」会让「成员自己否掉」和「决策人根本没在场」无法区分，
    事后复盘归因就缺一块。未到访（待体验）的行不要求填。
    """
    col = "决策人是否到场"
    if sd is None or not sd.has("SOP体验成功") or not sd.has(col):
        chk.skip("AIOPS-090", "决策人是否到场", "缺 SOP体验成功 或 决策人是否到场 列")
        return
    checked = 0
    for row_no, r in _iter(sd, ["SOP体验成功", col]):
        status = str(r.get("SOP体验成功") or "")
        if not status or "待体验" in status:
            continue                      # 尚未到访，不做要求
        checked += 1
        val = str(r.get(col) or "").strip()
        if val in ("", "未记录"):
            chk.add("WARN", "AIOPS-090", f"{sd.sheet}::行{row_no}::{col}",
                    f"已体验（{status}）但决策人到场记为「{val or '空'}」",
                    "填 在场(决策人)/在场(非决策人)/不在场；「未记录」会污染转化归因")
    if checked == 0:
        chk.skip("AIOPS-090", "决策人是否到场", "没有已体验的行")


def check_fk(chk: Checker, sd, name_col: str, allowed: set[str], label: str,
             level="ERROR"):
    """外键断言：姓名必须能在名册里找到。

    刻意不用「生源归属」做守卫 —— 那是公式列，缓存一空就整段静默跳过，
    等于断言失效。改用参数字典的「排期成员名单」这类静态列做基准。
    """
    if sd is None or not sd.has(name_col):
        chk.skip("AIOPS-040", label, "缺表或缺姓名列")
        return
    if not allowed:
        chk.skip("AIOPS-040", label, "名册为空")
        return
    checked = 0
    for row_no, r in _iter(sd, [name_col]):
        v = r.get(name_col)
        if v in (None, ""):
            continue
        checked += 1
        if str(v).strip() not in allowed:
            chk.add(level, "AIOPS-040", f"{sd.sheet}::行{row_no}::{name_col}",
                    f"{label}「{v}」找不到对应记录", "姓名写错或台账未建档")
    if checked == 0:
        chk.skip("AIOPS-040", label, "没有可校验的行")


def check_total_row(chk: Checker, sd, amount_col="实训教练导师酬金",
                    key_cols=("日期", "成员姓名")):
    """无标识但有数值的行：只排除 + 留痕，不猜它的口径。

    2026-11-19 实测：流水末行只有「实训教练导师酬金 = 1560」，而明细之和是 3225，
    两者不等，说明它不是全表合计（可能是某个筛选区间的残留或手工数）。
    在口径未定前，既不判它错，也不让它污染明细行数与必填校验。
    """
    if sd is None or not sd.has(amount_col):
        return
    detail_sum = 0.0
    totals: list[tuple[int, float]] = []
    for row_no, r in _iter(sd, [amount_col]):
        v = _num(r.get(amount_col))
        if v is None:
            continue
        if _is_total_row(r, key_cols):
            totals.append((row_no, v))
        else:
            detail_sum += v
    for row_no, v in totals:
        chk.add("WARN", "AIOPS-070", f"{sd.sheet}::行{row_no}::{amount_col}",
                f"无日期/姓名但有导师酬金 {v:g}，已排除在明细与必填校验外（明细之和 {detail_sum:g}）",
                "若为合计行请注明统计口径；若为漏填记录请补全标识")


_EXCEL_ERRS = {"#REF!", "#NAME?", "#VALUE!", "#N/A", "#DIV/0!", "#NUM!", "#NULL!"}
_NAME_TYPOS = ("示例人员37", "示例人员44")

# 条件格式失效形态 → (中文名, 处理建议)
_CF_KINDS = {
    "formula": ("判定公式为空",
                "保存时清空了 expression formula，条件恒假不上色；"
                "修复：python3 tools/safe_xlsx.py repair <表> --auto"),
    "color": ("填充色丢失",
              "dxf 填充色被写成 00000000，条件成立也不上色；"
              "修复：python3 tools/safe_xlsx.py repair <表> --auto"),
}


def scan_conditional_formatting(path: str) -> list:
    """扫描一份 xlsx 的条件格式，返回失效项 [(sheet, sqref, kind)]。

    kind ∈ {'formula', 'color'}。本项目全部 expression 规则都设背景色，
    所以「无填充」即异常。

    ⚠️ 必须对**原文件**调用。LibreOffice 重算副本（--convert-to）会丢 dxf
    填充色，拿副本查必然假阳性。
    """
    import openpyxl

    out = []
    try:
        wb = openpyxl.load_workbook(path)
    except Exception:
        return out
    for sn in wb.sheetnames:
        ws = wb[sn]
        if getattr(ws, "sheet_state", "visible") != "visible":
            continue
        for cf_range in ws.conditional_formatting:
            for rule in cf_range.rules:
                if getattr(rule, "type", None) != "expression":
                    continue
                fml = getattr(rule, "formula", None)
                if (not fml) or all(
                    str(x).strip() in ("", '""', "''", "None", "none") for x in fml
                ):
                    out.append((sn, str(cf_range.sqref), "formula"))
                    continue
                fg = None
                if rule.dxf and rule.dxf.fill and rule.dxf.fill.fgColor:
                    fg = rule.dxf.fill.fgColor.rgb
                if (not fg) or str(fg) in ("00000000", "None", ""):
                    out.append((sn, str(cf_range.sqref), "color"))
    return out


def check_cf_on_file(chk: "Checker", path: str, where: str | None = None) -> None:
    """对原文件查条件格式，逐 sheet 汇总成 WARN。

    单独成函数，是为了绕开 `ensure_formula_cache()` 的重算副本——
    副本由 LibreOffice 转换而来，dxf 颜色会被丢弃，只能查原件。
    """
    items = scan_conditional_formatting(path)
    if not items:
        return
    by_sheet: dict[str, dict[str, list]] = {}
    for sn, sq, kind in items:
        by_sheet.setdefault(sn, {"formula": [], "color": []})[kind].append(sq)
    for sn, d in by_sheet.items():
        for kind, (tag, tip) in _CF_KINDS.items():
            if not d[kind]:
                continue
            uniq = sorted(set(d[kind]))
            chk.add("WARN", "AIOPS-013", f"{sn}::条件格式",
                    f"{len(uniq)} 组规则{tag}：{'、'.join(uniq[:5])}"
                    + ("…" if len(uniq) > 5 else ""),
                    tip)


def check_workbook_health(chk: Checker, book: Book, label: str, check_dv: bool = False):
    """AIOPS-011 全簿公式错误值扫描；AIOPS-012 关键下拉验证与同列公式连续性。"""
    import openpyxl
    from openpyxl.utils import get_column_letter
    from openpyxl.utils.cell import range_boundaries

    try:
        wb_v = openpyxl.load_workbook(book.path, read_only=True, data_only=True)
    except Exception:
        return
    try:
        for sh in wb_v.sheetnames:
            ws = wb_v[sh]
            if getattr(ws, "sheet_state", "visible") != "visible":
                continue
            for r_idx, row in enumerate(ws.iter_rows(max_row=600, values_only=False), start=1):
                for cell in row:
                    val = cell.value
                    is_err = (getattr(cell, "data_type", None) == "e") or (
                        isinstance(val, str) and val.strip() in _EXCEL_ERRS
                    )
                    if is_err:
                        col_l = get_column_letter(cell.column)
                        chk.add("ERROR", "AIOPS-011", f"{label}::{sh}::{col_l}{r_idx}",
                                f"单元格存在公式错误值「{val}」", "定位引用或除零源头并修复")
    finally:
        wb_v.close()

    if not check_dv:
        return

    try:
        wb_f = openpyxl.load_workbook(book.path, data_only=False)
    except Exception:
        return
    try:
        if "排期与用量流水" in wb_f.sheetnames:
            ws_flow = wb_f["排期与用量流水"]
            last_row = 5
            for r in range(6, ws_flow.max_row + 1):
                if ws_flow.cell(r, 6).value not in (None, ""):
                    last_row = r
            has_dict_dv = False
            max_dv_row = 0
            for dv in ws_flow.data_validations.dataValidation:
                if dv.type != "list":
                    continue
                f1 = str(dv.formula1 or "")
                covers_h = False
                for part in str(dv.sqref).split():
                    c1, r1, c2, r2 = range_boundaries(part)
                    if c1 <= 8 <= c2:
                        covers_h = True
                        max_dv_row = max(max_dv_row, r2)
                if covers_h and "参数字典" in f1:
                    has_dict_dv = True
            if not has_dict_dv:
                chk.add("ERROR", "AIOPS-012", "排期与用量流水::H列下拉",
                        "上课实训教练下拉未引用《参数字典》（可能退化为硬编码）",
                        "改为 =参数字典!$E$5:$E$16 避免遗漏新人或残留错字")
            elif max_dv_row < last_row:
                chk.add("WARN", "AIOPS-012", "排期与用量流水::H列下拉",
                        f"下拉范围只覆盖到行 {max_dv_row} < 末条记录行 {last_row}",
                        "扩展数据验证范围至少至行 500")

        for sh_name, r_start, key_c in (("成员交付台账", 7, 3), ("排期与用量流水", 6, 6)):
            if sh_name not in wb_f.sheetnames:
                continue
            ws = wb_f[sh_name]
            active_rows = [r for r in range(r_start, ws.max_row + 1)
                           if ws.cell(r, key_c).value not in (None, "")
                           and "合计" not in str(ws.cell(r, key_c).value)]
            if len(active_rows) < 5:
                continue
            # 「本校其他」成员常被排除在复盘追踪之外，其成绩类列只能手填
            # （如示例人员07/示例人员14的复习正确率），不应算作「公式被覆盖」
            other_rows = set()
            if sh_name == "成员交付台账":
                cat_c = 0
                for c in range(1, ws.max_column + 1):
                    if "成员分类" in str(ws.cell(6, c).value or ""):
                        cat_c = c
                        break
                if cat_c:
                    for r in active_rows:
                        if str(ws.cell(r, cat_c).value or "").strip() == "本校其他":
                            other_rows.add(r)
            for c in range(1, ws.max_column + 1):
                f_rows = []
                non_f = []
                for r in active_rows:
                    v = ws.cell(r, c).value
                    is_f = (isinstance(v, str) and v.startswith("=")) or (
                        type(v).__name__ in ("ArrayFormula", "DataTableFormula")
                    )
                    if is_f:
                        f_rows.append(r)
                    elif r in other_rows:
                        continue
                    else:
                        non_f.append(r)
                if len(f_rows) >= len(active_rows) * 0.8 and non_f:
                    col_l = get_column_letter(c)
                    sample = ",".join(str(r) for r in non_f[:4])
                    chk.add("WARN", "AIOPS-012", f"{sh_name}::{col_l}列",
                            f"公式列在行 {sample} 出现非公式值/空值（{len(f_rows)}/{len(active_rows)} 行为公式）",
                            "检查是否被手工覆盖或漏拖公式")

        # AIOPS-013（条件格式）不在这里做——本函数接收的可能是 LibreOffice
        # 重算副本（wb_cache_*），其 dxf 填充色在转换时就会被丢弃，查了必假阳性。
        # 该项由 run_checks 对「原文件」调用 check_cf_on_file() 负责。
    finally:
        wb_f.close()


def check_live_extended(chk: Checker, book_stu: Book | None, book_exp: Book | None,
                        book_ta: Book | None, read_sd, flow_detail, board_sd,
                        dict_sd, ta_sd):
    """现用三表扩展断言：AIOPS-041/042/043/051/052/071。"""
    import openpyxl

    # 1. AIOPS-043: 实训教练花名册外键 + 黑名单错别字扫查
    if ta_sd is not None and ta_sd.has("实训教练姓名"):
        ta_names = {str(r.get("实训教练姓名") or "").strip()
                    for r in ta_sd.rows if r.get("实训教练姓名") not in (None, "")}
        allowed_tas = ta_names | {"历史A", "历史B", "历史C"}
        if dict_sd is not None and dict_sd.has("实训教练团队名单"):
            for row_no, r in _iter(dict_sd, ["实训教练团队名单"]):
                nm = str(r.get("实训教练团队名单") or "").strip()
                if nm and nm not in allowed_tas:
                    chk.add("ERROR", "AIOPS-043", f"参数字典::行{row_no}::实训教练团队名单",
                            f"实训教练「{nm}」不在《实训教练档案与排班库》或历史代号中",
                            "核对是否写错字或漏建实训教练档案")
        if flow_detail:
            for i, r in enumerate(flow_detail):
                nm = str(r.get("上课实训教练") or "").strip()
                if nm and nm not in allowed_tas:
                    chk.add("ERROR", "AIOPS-043", f"排期与用量流水::上课实训教练({nm})",
                            f"上课实训教练「{nm}」不在《实训教练档案与排班库》或历史代号中",
                            "检查实训教练姓名拼写或先入实训教练档案")

    # 黑名单错别字：在姓名/名单核心列直接拦截
    typo_targets = [
        (read_sd, ["成员姓名"]),
        (dict_sd, ["排期成员名单", "实训教练团队名单"]),
        (ta_sd, ["实训教练姓名"]),
    ]
    for sd, cols in typo_targets:
        if sd is None:
            continue
        for col in cols:
            if not sd.has(col):
                continue
            for row_no, r in _iter(sd, [col]):
                v = str(r.get(col) or "")
                for bad in _NAME_TYPOS:
                    if bad in v:
                        chk.add("ERROR", "AIOPS-043", f"{sd.sheet}::行{row_no}::{col}",
                                f"出现历史错别字「{bad}」（原文「{v}」）", "统一修正为正名")
    for r in flow_detail or []:
        for col in ("成员姓名", "上课实训教练"):
            v = str(r.get(col) or "")
            for bad in _NAME_TYPOS:
                if bad in v:
                    chk.add("ERROR", "AIOPS-043", f"排期与用量流水::{col}({v})",
                            f"出现历史错别字「{bad}」", "统一修正为正名")

    # 2. AIOPS-071: 实训导师管理台账（兼容旧版实训教练档案与排班库）全横幅及序号连续性
    if book_stu is not None and book_stu.has_sheet("实训导师管理台账"):
        ta_book_owner, ta_sheet_name = book_stu, "实训导师管理台账"
    elif book_stu is not None and book_stu.has_sheet("实训教练排班与能力库"):
        ta_book_owner, ta_sheet_name = book_stu, "实训教练排班与能力库"
    else:
        ta_book_owner, ta_sheet_name = book_ta, "实训教练档案与排班库"
    if ta_book_owner is not None and ta_sd is not None:
        seqs = [_num(r.get("序号")) for r in ta_sd.rows if _num(r.get("序号")) is not None]
        if seqs and seqs != list(range(1, len(seqs) + 1)):
            chk.add("WARN", "AIOPS-071", f"{ta_sheet_name}::序号",
                    f"序号不连续或有重复：{seqs}", "重排为 1~N 连续序号")
        if ta_sd.has("状态与流向分类"):
            active_ta = sum(
                1 for r in ta_sd.rows
                if any(k in str(r.get("状态与流向分类") or "") for k in ("主力", "新锐", "主讲导师"))
                and not any(k in str(r.get("状态与流向分类") or "") for k in ("停用", "跨校", "支援"))
            )
            cross_ta = sum(1 for r in ta_sd.rows if "本组招培" in str(r.get("状态与流向分类") or ""))
            check_kpi(chk, ta_book_owner, ta_sheet_name, "本组在岗可排期人力", active_ta)
            check_kpi(chk, ta_book_owner, ta_sheet_name, "📤 跨校调配支援人数", cross_ta)
        for _col_h, _kpi_h in (("11月带课(h)", "11月本组累计带课"), ("10月带课(h)", "10月本组累计带课")):
            if ta_sd.has(_col_h):
                h_sum = sum(_num(r.get(_col_h)) or 0.0 for r in ta_sd.rows)
                val_m4, raw_m4 = ta_book_owner.kpi(ta_sheet_name, _kpi_h)
                if val_m4 is not None and abs(val_m4 - h_sum) > 0.1:
                    chk.add("WARN", "AIOPS-071", f"{ta_sheet_name}::M4",
                            f"横幅 {_kpi_h} {val_m4:g}h ≠ 明细合计 {h_sum:g}h（原文「{raw_m4}」）",
                            "检查 SUM 范围")
                break

    # 3. AIOPS-052: 实训导师结算表（兼容旧名实训教练课时与工资核算）12月主表 + 11月定稿 + 10月归档 ↔ 排期流水重算 + 当月流水实时实训教练计费（ERROR 强校验）
    if book_stu is not None and book_stu.has_sheet("实训导师结算表"):
        gz_book_owner, gz_sheet_name = book_stu, "实训导师结算表"
    elif book_stu is not None and book_stu.has_sheet("实训教练课时与工资核算"):
        gz_book_owner, gz_sheet_name = book_stu, "实训教练课时与工资核算"
    else:
        gz_book_owner, gz_sheet_name = book_ta, "实训教练课时与工资核算"
    if gz_book_owner is not None and gz_book_owner.has_sheet(gz_sheet_name) and flow_detail:
        try:
            wb_ta = openpyxl.load_workbook(gz_book_owner.path, data_only=True)
            ws_gz = wb_ta[gz_sheet_name]
            cur_ym = datetime.date.today().strftime("%Y-%m")
            target_yms = {"2026-10", "2026-11", cur_ym}
            flow_hrs = {ym: {} for ym in target_yms}
            flow_fee = {ym: {} for ym in target_yms}
            cur_m_fee = {}
            seen_ret = set()
            for r in flow_detail:
                ym = str(r.get("年月") or "").strip()
                if ym not in target_yms:
                    continue
                ta = str(r.get("上课实训教练") or "").strip()
                if not ta or "历史" in ta:
                    continue
                if "已完课" not in str(r.get("完课状态") or ""):
                    continue
                if ym == cur_ym:
                    cur_m_fee[ta] = cur_m_fee.get(ta, 0.0) + (_num(r.get("实训教练导师酬金")) or 0.0)
                owner = str(r.get("生源归属") or "").strip()
                if owner.startswith("外校"):
                    continue
                hrs = _num(r.get("时长h")) or 0.0
                ctype = str(r.get("课程类型") or "").strip()
                if ctype == "阶段复盘":
                    k = (str(r.get("日期") or "")[:10], str(r.get("开始时间") or "")[:5], ta)
                    if k in seen_ret:
                        continue
                    seen_ret.add(k)
                flow_hrs[ym][ta] = flow_hrs[ym].get(ta, 0.0) + hrs
                flow_fee[ym][ta] = flow_fee[ym].get(ta, 0.0) + hrs * RATE_HOUR

            # 按分段标题行动态解析《实训教练课时与工资核算》各月份表（兼容12月主表+11月/10月紧凑归档）
            sec_ym = None
            gz_by_ym = {}
            for r in range(4, ws_gz.max_row + 1):
                c_a = str(ws_gz.cell(r, 1).value or "").strip()
                c_b = str(ws_gz.cell(r, 2).value or "").strip()
                if any(k in c_a for k in ("一、", "二、", "三、")):
                    if "12" in c_a:
                        sec_ym = "2026-12"
                    elif "11" in c_a:
                        sec_ym = "2026-11"
                    elif "10" in c_a:
                        sec_ym = "2026-10"
                    else:
                        sec_ym = None
                    if sec_ym:
                        gz_by_ym.setdefault(sec_ym, ({}, {}))
                    continue
                if not sec_ym:
                    continue
                if any(k in c_a for k in ("合计", "汇总", "总额")):
                    sec_ym = None
                    continue
                if not c_b or c_b == "实训教练姓名" or "历史" in c_b:
                    continue
                gh = _num(ws_gz.cell(r, 7).value) or 0.0
                gf = _num(ws_gz.cell(r, 8).value) or 0.0
                gz_by_ym[sec_ym][0][c_b] = gz_by_ym[sec_ym][0].get(c_b, 0.0) + gh
                gz_by_ym[sec_ym][1][c_b] = gz_by_ym[sec_ym][1].get(c_b, 0.0) + gf

            for ym_chk in sorted(gz_by_ym):
                gh_map, gf_map = gz_by_ym[ym_chk]
                fh_map, ff_map = flow_hrs.get(ym_chk, {}), flow_fee.get(ym_chk, {})
                mon_lbl = f"{int(ym_chk.split('-')[1])}月"
                for ta in sorted(set(fh_map) | set(gh_map)):
                    if abs(fh_map.get(ta, 0.0) - gh_map.get(ta, 0.0)) > 0.05 or abs(ff_map.get(ta, 0.0) - gf_map.get(ta, 0.0)) > 0.5:
                        chk.add("WARN", "AIOPS-052", f"{gz_sheet_name}::{mon_lbl}::{ta}",
                                f"工资表 {gh_map.get(ta, 0):g}h/{gf_map.get(ta, 0):g}元 ≠ 流水重算 {fh_map.get(ta, 0):g}h/{ff_map.get(ta, 0):g}元",
                                f"核对实训教练{mon_lbl}课时与导师酬金口径")

            cur_hrs, cur_fee = flow_hrs.get(cur_ym, {}), flow_fee.get(cur_ym, {})
            for ta in sorted(set(cur_fee) | set(cur_m_fee)):
                if abs(cur_fee.get(ta, 0.0) - cur_m_fee.get(ta, 0.0)) > 0.5:
                    chk.add("ERROR", "AIOPS-052", f"排期与用量流水::{cur_ym}实时实训教练导师酬金::{ta}",
                            f"流水 M 列合计 {cur_m_fee.get(ta, 0):g}元 ≠ 按口径重算 {cur_fee.get(ta, 0):g}元（{cur_hrs.get(ta, 0):g}h × {RATE_HOUR:g}）",
                            "检查当月流水 M 列公式、外校免计费标记或同时段阶段复盘去重口径")
            if cur_hrs:
                tot_h = sum(cur_hrs.values())
                tot_f = sum(cur_fee.values())
                breakdown = "、".join(f"{ta} {cur_hrs[ta]:g}h/{cur_fee[ta]:g}元" for ta in sorted(cur_hrs))
                chk.add("INFO", "AIOPS-052", f"{gz_sheet_name}::{cur_ym}实时",
                        f"{cur_ym} 流水实时计费与 M 列校验一致：{tot_h:g}h / {tot_f:g}元（{breakdown}）", "")
            wb_ta.close()
        except Exception:
            pass

    # 4. AIOPS-041 / 042 / 051: 成员实训台账盲区页签与内部重算
    if book_stu is None or read_sd is None:
        return

    # AIOPS-042: 成员档案与成绩库同步
    if book_stu.has_sheet("成员档案与成绩库"):
        arch_sd = book_stu.sheet("成员档案与成绩库", candidates=["序号", "成员姓名"])
        if arch_sd is not None and arch_sd.has("成员姓名"):
            arch_names = {str(r.get("成员姓名") or "").strip() for r in arch_sd.rows if r.get("成员姓名")}
            for row_no, r in _iter(read_sd, ["成员姓名"]):
                nm = str(r.get("成员姓名") or "").strip()
                if nm and nm not in arch_names:
                    chk.add("ERROR", "AIOPS-042", f"成员档案与成绩库::缺{nm}",
                            f"《成员交付台账》行{row_no}成员「{nm}」在《成员档案与成绩库》中缺失",
                            "在《成员档案与成绩库》补齐对应同步行")

    # AIOPS-041: 复盘追踪（仅本校在册进表，本校其他不进表，数值与总计重算）
    if book_stu.has_sheet("复盘追踪"):
        try:
            wb_s = openpyxl.load_workbook(book_stu.path, data_only=True)
            ws_dk = wb_s["复盘追踪"]
            want_dk = set()
            excl_dk = set()
            for r in read_sd.rows:
                nm = str(r.get("成员姓名") or "").strip()
                if not nm:
                    continue
                cat = str(r.get("成员分类") or "").strip()
                if cat == "本校其他" or "外校" in cat:
                    excl_dk.add(nm)
                else:
                    want_dk.add(nm)
            tot_row = None
            got_dk = {}
            for r in range(7, ws_dk.max_row + 1):
                a_v = str(ws_dk.cell(r, 1).value or "")
                if "合计" in a_v:
                    tot_row = r
                    break
                b_v = str(ws_dk.cell(r, 2).value or "").strip()
                if b_v:
                    got_dk[b_v] = r
            for nm in sorted(want_dk - set(got_dk)):
                chk.add("ERROR", "AIOPS-041", f"复盘追踪::缺{nm}",
                        f"本校在册成员「{nm}」未出现在《复盘追踪》当月表内",
                        "检查《复盘追踪》同步行数与公式区间")
            for nm in sorted(excl_dk & set(got_dk)):
                chk.add("ERROR", "AIOPS-041", f"复盘追踪::行{got_dk[nm]}::{nm}",
                        f"本校其他成员「{nm}」不应进入《复盘追踪》",
                        "核对 B 列过滤条件 成员分类=\"本校在册\"")
            if tot_row:
                ws_dk_f = book_stu._wb_formulas["复盘追踪"] if hasattr(book_stu, "_wb_formulas") else None
                f_due = str(ws_dk_f.cell(tot_row, 7).value or "") if ws_dk_f is not None else ""
                excl_graduated = "不考核" in f_due and "SUMIF" in f_due
                sum_due = sum(
                    _num(ws_dk.cell(r, 7).value) or 0.0
                    for r in got_dk.values()
                    if not (excl_graduated and "已结课（不考核）" in str(ws_dk.cell(r, 13).value or ""))
                )
                sum_done = sum(
                    _num(ws_dk.cell(r, 8).value) or 0.0
                    for r in got_dk.values()
                    if not (excl_graduated and "已结课（不考核）" in str(ws_dk.cell(r, 13).value or ""))
                )
                got_tot_due = _num(ws_dk.cell(tot_row, 7).value) or 0.0
                got_tot_done = _num(ws_dk.cell(tot_row, 8).value) or 0.0
                if abs(sum_due - got_tot_due) > 0.1 or abs(sum_done - got_tot_done) > 0.1:
                    chk.add("WARN", "AIOPS-041", f"复盘追踪::行{tot_row}::合计",
                            f"总计行 {got_tot_done:g}/{got_tot_due:g} ≠ 当月明细合计 {sum_done:g}/{sum_due:g}",
                            "检查总计行 SUM 区间是否覆盖完整")
                elapsed_days = sum(
                    1 for c in range(14, 45)
                    if (_num(ws_dk.cell(tot_row, c).value) or 0.0) > 0
                )
                today_d = datetime.date.today()
                for nm, r in got_dk.items():
                    due_r = _num(ws_dk.cell(r, 7).value) or 0.0
                    done_r = _num(ws_dk.cell(r, 8).value) or 0.0
                    if due_r > 0 and ws_dk.cell(r, 10).value not in (None, ""):
                        dorm = str(ws_dk.cell(r, 4).value or "").strip()
                        if dorm == "周末集中":
                            first_d = parse_date(ws_dk.cell(r, 5).value)
                            sub = (first_d.day - 1) if (first_d and first_d.year == today_d.year and first_d.month == today_d.month) else 0
                            denom = max(1.0, (elapsed_days - sub) / 7.0)
                        else:
                            denom = max(1.0, due_r / 7.0)
                        exp_w = round(done_r / denom, 1)
                        got_w = _num(ws_dk.cell(r, 10).value) or 0.0
                        if abs(exp_w - got_w) > 0.11:
                            chk.add("WARN", "AIOPS-041", f"复盘追踪::行{r}::{nm}::周均复盘",
                                    f"周均 {got_w:g} ≠ 自然周7天折算 {exp_w:g}",
                                    "确认是否仍误用 ÷5 口径")
            wb_s.close()
        except Exception:
            pass

    # AIOPS-051: 成员交付台账 ↔ 排期流水重算 & 月度看板完整性
    if flow_detail:
        calc_new, calc_rev, calc_pre = {}, {}, {}
        flow_names = set()
        ext_names = set()   # 外校支援不计费，不进在读中枢、也不进月度看板（用户口径）
        for r in flow_detail:
            nm = str(r.get("成员姓名") or "").strip()
            if not nm:
                continue
            if "外校支援" in str(r.get("生源归属") or ""):
                ext_names.add(nm)
                continue
            flow_names.add(nm)
            hrs = _num(r.get("时长h")) or 0.0
            st = str(r.get("完课状态") or "").strip()
            ct = str(r.get("课程类型") or "").strip()
            if "已完课" in st:
                if ct == "新课":
                    calc_new[nm] = calc_new.get(nm, 0.0) + hrs
                elif ct == "复习":
                    calc_rev[nm] = calc_rev.get(nm, 0.0) + hrs
            elif "预排期" in st and ct != "阶段复盘":
                calc_pre[nm] = calc_pre.get(nm, 0.0) + hrs
        for row_no, r in _iter(read_sd, ["成员姓名"]):
            nm = str(r.get("成员姓名") or "").strip()
            if not nm:
                continue
            for col_lbl, exp_map in (("已上新课(h)", calc_new), ("已上复习(h)", calc_rev), ("预排未上(h)", calc_pre)):
                if not read_sd.has(col_lbl):
                    continue
                got_v = _num(r.get(col_lbl)) or 0.0
                exp_v = round(exp_map.get(nm, 0.0), 2)
                if abs(got_v - exp_v) > 0.05:
                    chk.add("ERROR", "AIOPS-051", f"成员交付台账::行{row_no}::{nm}::{col_lbl}",
                            f"表内 {got_v:g}h ≠ 流水重算 {exp_v:g}h",
                            "检查 SUMIFS 公式口径（新课/复习/预排不含阶段复盘）")

        if board_sd is not None and board_sd.has("成员姓名"):
            board_names = {str(r.get("成员姓名") or "").strip()
                           for r in board_sd.rows
                           if r.get("成员姓名") and "合计" not in str(r.get("成员姓名"))}
            missing_b = sorted(flow_names - board_names - ext_names)
            if missing_b:
                chk.add("WARN", "AIOPS-051", "月度看板::成员清单",
                        f"看板左侧缺少排期流水成员：{'、'.join(missing_b)}",
                        "按需补齐月度看板成员行，避免月度总课时少算")
            tot_rows = [r for r in board_sd.rows if "合计" in str(r.get("成员姓名") or "") or "合计" in str(r.get("序号") or "")]
            det_rows = [r for r in board_sd.rows if r.get("成员姓名") and "合计" not in str(r.get("成员姓名"))]
            if tot_rows and det_rows:
                tr = tot_rows[-1]
                for col_lbl in ("9月课时(h)", "10月已上(h)", "10月课次", "11月排期(h)", "12月排期(h)", "累计新课(h)", "累计复习(h)", "累计已上(h)", "未来预排(h)", "10月用量核算(元)"):
                    if not board_sd.has(col_lbl):
                        continue
                    got_t = _num(tr.get(col_lbl))
                    if got_t is None:
                        continue
                    exp_t = sum(_num(r.get(col_lbl)) or 0.0 for r in det_rows)
                    if abs(got_t - exp_t) > 0.1:
                        chk.add("WARN", "AIOPS-051", f"月度看板::合计行::{col_lbl}",
                                f"合计 {got_t:g} ≠ 明细之和 {exp_t:g}",
                                "检查看板第18行 SUM 公式区间")


def check_kpi(chk: Checker, book: Book, sheet: str, label: str, actual: int):
    value, raw = book.kpi(sheet, label)
    if value is None:
        chk.add("WARN", "AIOPS-070", f"{sheet}::横幅「{label}」",
                "横幅指标读不到数值", "横幅被改结构或合并单元格位置变了")
        return
    if int(round(value)) != actual:
        chk.add("ERROR", "AIOPS-070", f"{sheet}::横幅「{label}」",
                f"横幅 {value:.0f} ≠ 明细行数 {actual}（原文「{raw}」）",
                "统计范围漏行或多算，是最典型的静默错误")


# ---------------------------------------------------------------- 主流程
def run_target(target_label: str, files: dict[str, str], report_all=False,
               cross_base: str | None = None) -> list[Issue]:
    chk = Checker(target_label)
    check_files(chk, files)

    book_stu = book_exp = book_ta = None
    read_sd = board_sd = dict_sd = ta_sd = None
    flow_detail = []
    try:
        if "01" in files:
            book_stu = _open(chk, files["01"], os.path.basename(files["01"]))
            if book_stu is None:
                pass
            elif _is_legacy(book_stu, "成员交付台账"):
                chk.add("INFO", "AIOPS-002", os.path.basename(files["01"]),
                        "旧结构（分分部宽表），批次 1 整体不覆盖",
                        "归档期数据；若需回溯校验，另做旧结构适配器")
            else:
                check_workbook_health(chk, book_stu, "成员实训台账",
                                      check_dv=(target_label == "现用三表"))
            read_sd = check_sheet_shape(chk, book_stu, "成员交付台账")
            flow_sd = check_sheet_shape(chk, book_stu, "排期与用量流水")
            board_sd = check_sheet_shape(chk, book_stu, "月度看板")
            dict_sd = check_sheet_shape(chk, book_stu, "参数字典")

            # ---- 成员交付台账 ----
            check_unique(chk, read_sd, ["成员姓名"], "成员姓名")
            check_required_values(chk, read_sd, ["成员姓名", "分部", "报名课程包", "应学单元数"])
            check_enum(chk, read_sd, "分部", ENUM_CAMPUS)
            check_enum(chk, read_sd, "学习模式", ENUM_DORM)
            check_enum(chk, read_sd, "体验档位", list(STD_SPEED), level="WARN")
            check_number(chk, read_sd, "应学单元数", lo=1, integer=True)
            check_number(chk, read_sd, "已学单元数", lo=0, integer=True)
            check_number(chk, read_sd, "每周计划(h)", lo=2, hi=8, level="WARN")
            # 开始上课日：允许预排开课，上限今天+60（rules.yaml C-05 已裁决）
            check_booking_date(chk, read_sd, "开始上课日")
            check_word_bank_match(chk, read_sd, dict_sd)
            check_progress(chk, read_sd, dict_sd)

            if read_sd is not None and read_sd.has("开始上课日") and read_sd.has("原定结课日"):
                for row_no, r in _iter(read_sd, ["开始上课日", "原定结课日"]):
                    a, b = parse_date(r.get("开始上课日")), parse_date(r.get("原定结课日"))
                    if a and b and b <= a:
                        chk.add("ERROR", "AIOPS-060", f"成员交付台账::行{row_no}::原定结课日",
                                f"结课日 {b} 不晚于开课日 {a}", "工期算出来会是负数")
            # ---- 排期与用量流水 ----
            check_required_values(chk, flow_sd, ["日期", "成员姓名", "时长h"], skip_total=True,
                                  skip_if_all_blank=("成员姓名", "时长h", "上课实训教练"))
            flow_detail = ([r for r in flow_sd.rows if not _is_total_row(r)]
                           if flow_sd is not None else [])
            check_total_row(chk, flow_sd, "实训教练导师酬金")
            check_unique(chk, flow_sd, ["日期", "开始时间", "成员姓名"], "课程记录")
            check_enum(chk, flow_sd, "生源归属", ENUM_SOURCE_OWNER)
            check_enum(chk, flow_sd, "课程类型", ENUM_COURSE, level="WARN")
            check_number(chk, flow_sd, "时长h", lo=0.5, hi=6, multiple=0.5)
            check_date(chk, flow_sd, "日期", lo=datetime.date(2026, 1, 1),
                       hi=datetime.date.today() + datetime.timedelta(days=60))
            if flow_sd is not None and flow_sd.has("课程类型"):
                for row_no, r in _iter(flow_sd, ["日期", "年月", "星期"]):
                    d = parse_date(r.get("日期"))
                    if not d:
                        continue
                    if r.get("年月") not in (None, "") and str(r.get("年月")).strip() != d.strftime("%Y-%m"):
                        chk.add("WARN", "AIOPS-055", f"排期与用量流水::行{row_no}::年月",
                                f"年月「{r.get('年月')}」≠ 日期所属 {d.strftime('%Y-%m')}",
                                "公式未随日期更新，WPS 保存后常见")
                    if r.get("星期") not in (None, "") and str(r.get("星期")).strip() != "周" + WEEKDAYS[d.weekday()]:
                        chk.add("WARN", "AIOPS-055", f"排期与用量流水::行{row_no}::星期",
                                f"星期「{r.get('星期')}」≠ 实际周{WEEKDAYS[d.weekday()]}", "")
            if flow_sd is not None and flow_sd.has("时长h") and flow_sd.has("实训教练导师酬金"):
                for row_no, r in _iter(flow_sd, ["时长h", "实训教练导师酬金", "生源归属", "备注", "课程类型", "完课状态"]):
                    h, fee = _num(r.get("时长h")), _num(r.get("实训教练导师酬金"))
                    if h is None or fee is None:
                        continue
                    if str(r.get("课程类型") or "").strip() == "阶段复盘":
                        continue      # 阶段复盘按小班时段计费（同段只付一次），不适用 人头×时长
                    owner = str(r.get("生源归属") or "").strip()
                    note = str(r.get("备注") or "")
                    settled = "历史" in note          # 历史补录，导师酬金当年已结清
                    pre_sched = "已完课" not in str(r.get("完课状态") or "")
                    expect = 0.0 if (pre_sched or owner.startswith("外校") or settled) else round(h * RATE_HOUR, 2)
                    if abs(expect - fee) > 0.01:
                        chk.add("WARN", "AIOPS-050", f"排期与用量流水::行{row_no}::实训教练导师酬金",
                                f"导师酬金 {fee} ≠ 时长 {h}h×{RATE_HOUR:g} = {expect:g}",
                                f"若已调价请改 RATE_HOUR（当前 {RATE_HOUR:g}）")

            # ---- 月度看板 ----
            if board_sd is not None:
                left = [r for r in board_sd.rows
                        if r.get("成员姓名") and "合计" not in str(r.get("成员姓名"))]
                check_unique(chk, board_sd, ["成员姓名"], "看板成员姓名")
                check_enum(chk, board_sd, "生源归属", ENUM_SOURCE_OWNER)

            # ---- 参数字典 ----
            if dict_sd is not None:
                check_unique(chk, dict_sd, ["课程包代码"], "课程包代码")
                check_number(chk, dict_sd, "标准单元数", lo=1, integer=True)
                # AIOPS-046 参数字典是被校验对象：单元数、标准工期天数都要对上 rules.yaml
                _wb = _load_word_books()
                _days = _load_book_days()
                if _wb and dict_sd.has("课程包代码") and dict_sd.has("标准单元数"):
                    for row_no, r in _iter(dict_sd, ["课程包代码", "标准单元数"]):
                        code = str(r.get("课程包代码") or "").strip()
                        got = _num(r.get("标准单元数"))
                        if code in _wb and got is not None and abs(got - _wb[code]) > 0.5:
                            chk.add("ERROR", "AIOPS-046", f"参数字典::行{row_no}::标准单元数",
                                    f"{code} 单元数 {got:.0f} ≠ 定稿 {_wb[code]}",
                                    "参数字典是数据不是标准；以《SOP速查手册 v3.0》2.1 为准修正")
                if _days and dict_sd.has("课程包代码") and dict_sd.has("标准工期天数(天)"):
                    for row_no, r in _iter(dict_sd, ["课程包代码", "标准工期天数(天)"]):
                        code = str(r.get("课程包代码") or "").strip()
                        got = _num(r.get("标准工期天数(天)"))
                        if code in _days and got is not None and abs(got - _days[code]) > 0.5:
                            chk.add("ERROR", "AIOPS-046", f"参数字典::行{row_no}::标准工期天数(天)",
                                    f"{code} 标准工期 {got:.0f} 天 ≠ 定稿 {_days[code]} 天",
                                    "标准工期天数错会让课时与用量核算整套偏离")

                if dict_sd.has("体验档位") and dict_sd.has("标准速度(单元/节)"):
                    for row_no, r in _iter(dict_sd, ["体验档位", "标准速度(单元/节)"]):
                        tier = str(r.get("体验档位") or "").strip()
                        speed = _num(r.get("标准速度(单元/节)"))
                        if tier in STD_SPEED and speed and abs(speed - STD_SPEED[tier]) > 0.5:
                            chk.add("WARN", "AIOPS-050", f"参数字典::行{row_no}::标准速度(单元/节)",
                                    f"{tier} 档速度 {speed:.0f} ≠ 标准 {STD_SPEED[tier]}", "")

            # ---- KPI 对账 ----
            if read_sd is not None:
                check_kpi(chk, book_stu, "成员交付台账", "在册总人数", len(read_sd))
            if flow_sd is not None:
                check_kpi(chk, book_stu, "排期与用量流水", "累计排期总场次", len(flow_detail))

            # ---- 跨表外键（基准＝参数字典静态名册，不依赖公式列）----
            if flow_sd is not None:
                roster = set()
                if dict_sd is not None and dict_sd.has("排期成员名单"):
                    roster = {str(v).strip() for v in dict_sd.present_values("排期成员名单")}
                checked_roster = bool(roster)
                if not roster and read_sd is not None:
                    roster = {str(v).strip() for v in read_sd.present_values("成员姓名")}
                check_fk(chk, flow_sd, "成员姓名", roster, "排期成员")
                if board_sd is not None:
                    board_roster = set(roster)
                    if read_sd is not None:
                        board_roster |= {str(v).strip()
                                         for v in read_sd.present_values("成员姓名")}
                    check_fk(chk, board_sd, "成员姓名", board_roster, "看板成员")
                if not checked_roster:
                    chk.add("WARN", "AIOPS-040", "参数字典",
                            "没读到「排期成员名单」，外键改用在读台账兜底（外校成员会被误判）",
                            "在参数字典补全排期名单后本项才完整")
        else:
            chk.add("ERROR", "AIOPS-001", "01_成员实训台账", "这一期没有 01 号文件", "")

        # ---- 体验测评记录表 ----
        if "02" in files:
            book_exp = _open(chk, files["02"], os.path.basename(files["02"]))
            if book_exp is None:
                pass
            elif _is_legacy(book_exp, "体验与跟单中枢"):
                chk.add("INFO", "AIOPS-002", os.path.basename(files["02"]),
                        "旧结构（分分部宽表），批次 1 整体不覆盖", "")
            exp_sd = check_sheet_shape(chk, book_exp, "体验与跟单中枢")
            check_unique(chk, exp_sd, ["序号"], "序号")
            check_required_values(chk, exp_sd, ["成员姓名", "体验日期", "分部"])
            exp_campuses = list(ENUM_CAMPUS)
            if book_stu is not None and book_stu.has_sheet("参数字典"):
                _dsd = book_stu.sheet("参数字典", candidates=HEADER_CANDIDATES["参数字典"])
                if _dsd is not None and _dsd.has("成员来源字典"):
                    for _src in _dsd.present_values("成员来源字典"):
                        _nm = str(_src).replace("本校-", "").strip()
                        if _nm and _nm not in exp_campuses:
                            exp_campuses.append(_nm)
            check_enum(chk, exp_sd, "分部", exp_campuses)
            check_enum(chk, exp_sd, "是否成交", ENUM_SIGN)
            check_number(chk, exp_sd, "用时MIN", lo=5, hi=30)
            wrong_col = "踩坑数" if (exp_sd is not None and exp_sd.has("踩坑数")) else "踩坑数"
            check_number(chk, exp_sd, wrong_col, lo=0, hi=14, integer=True)
            # 体验日期：预约类日期，允许未来，上限今天+60（rules.yaml C-05 已裁决）
            check_booking_date(chk, exp_sd, "体验日期")
            check_decision_maker_arrival(chk, exp_sd)
            if exp_sd is not None and exp_sd.has("SOP体验成功"):
                for row_no, r in _iter(exp_sd, ["SOP体验成功"]):
                    v = str(r.get("SOP体验成功") or "").strip()
                    # 现行表用「📅 待体验」表示未到访预约，与 ⏳ 同义，属合法状态
                    if v and not (v.startswith(("✅", "❌", "⏳", "📅")) or "待体验" in v):
                        chk.add("WARN", "AIOPS-030", f"体验与跟单中枢::行{row_no}::SOP体验成功",
                                f"判定值异常：「{v}」", "应为 ✅是 / ❌否 / ⏳或📅 待体验")
            if exp_sd is not None:
                # 横幅「累计登记总人数」已排除外校支援（规范基准「成员类型」），
                # 明细侧同样排除，否则会误报差额；无该列的旧包按原口径计。
                _exp_rows = [r for r in exp_sd.rows if r.get("成员姓名") not in (None, "")]
                if exp_sd.has("生源归属"):
                    _exp_rows = [r for r in _exp_rows
                                 if str(r.get("生源归属") or "").strip() != "外校支援"]
                check_kpi(chk, book_exp, "体验与跟单中枢", "累计登记总人数", len(_exp_rows))
                # 推荐课程包可能是组合值（"B1 B2 CQ"），按 token 校验，越界只 WARN
                if book_stu is not None and "01" in files:
                    try:
                        dict_book = Book(files["01"])
                        dsd = dict_book.sheet("参数字典", candidates=HEADER_CANDIDATES["参数字典"])
                        codes = {str(v).strip() for v in dsd.present_values("课程包代码")} if dsd else set()
                        dict_book.close()
                        if codes and exp_sd.has("推荐课程包"):
                            for row_no, r in _iter(exp_sd, ["推荐课程包"]):
                                raw = str(r.get("推荐课程包") or "").strip()
                                if not raw:
                                    continue
                                tokens = [t for t in raw.split() if t]
                                bad = []
                                for t in tokens:
                                    if t in codes:
                                        continue
                                    # "B2+CQ" 这种用 + 连接的组合，拆开逐个校验；
                                    # 不能反过来把 + 当分隔符，否则 B+ / A+ / C+ 会被拆坏
                                    parts = [p for p in t.replace("+", " ").split() if p]
                                    if parts and all(p in codes for p in parts):
                                        continue
                                    bad.append(t)
                                if bad:
                                    chk.add("WARN", "AIOPS-040", f"体验与跟单中枢::行{row_no}::推荐课程包",
                                            f"课程包代码 {bad} 不在参数字典（原文「{raw}」）",
                                            "组合推荐请用空格分隔标准代号")
                    except Exception as e:                     # 缺表不该炸整个检查
                        chk.add("WARN", "AIOPS-040", "参数字典", f"课程包校验跳过：{e}", "")

        # ---- 实训教练表（核心两表架构：实训导师管理台账含三要素与招培漏斗、实训导师结算表均已并入成员实训台账；向后兼容历史周度报告包旧 03 表）----
        ta_sd = None
        if book_stu is not None and book_stu.has_sheet("实训导师管理台账"):
            ta_sd = book_stu.sheet("实训导师管理台账", candidates=HEADER_CANDIDATES["实训导师管理台账"])
            if ta_sd is not None:
                # 仅截取区块一（实训教练明细行），遇到下方「二、」招聘漏斗标题行即止
                trimmed_rows = []
                for _r in ta_sd.rows:
                    if str(_r.get("序号") or "").strip().startswith("二、"):
                        break
                    trimmed_rows.append(_r)
                ta_sd.rows = trimmed_rows
                check_unique(chk, ta_sd, ["实训教练姓名"], "实训教练姓名")
                check_required_values(chk, ta_sd, ["实训教练姓名", "状态与流向分类"])
                if ta_sd.has("手机号"):
                    for row_no, r in _iter(ta_sd, ["手机号"]):
                        v = str(r.get("手机号") or "").strip()
                        if v in ("", "—", "-", "无", "/", "待补录"):
                            continue
                        if not (len(v) == 11 and v.isdigit()):
                            chk.add("WARN", "AIOPS-050", f"实训导师管理台账::行{row_no}::手机号",
                                    f"手机号格式异常：「{v}」", "")
                _assigned = sum(1 for _r in ta_sd.rows
                                if str(_r.get("招聘/培训导师") or "").strip() == "示例人员32")
                check_kpi(chk, book_stu, "实训导师管理台账", "本组累计招培总数", _assigned)

        if "03" in files and os.path.isfile(files["03"]):
            book_ta = _open(chk, files["03"], os.path.basename(files["03"]))
            ta_sd_old = (book_ta.sheet("实训教练档案与排班库",
                                       candidates=HEADER_CANDIDATES["实训教练档案与排班库"])
                         if book_ta is not None else None)
            if ta_sd is None:
                ta_sd = ta_sd_old
            if ta_sd_old is None:
                chk.add("INFO", "AIOPS-002", f"{os.path.basename(files['03'])}",
                        "该期实训教练表为旧结构（旧版分部拆分表），批次 1 不校验", "后续批次再适配")
            else:
                check_unique(chk, ta_sd_old, ["实训教练姓名"], "实训教练姓名")
                check_required_values(chk, ta_sd_old, ["实训教练姓名", "状态与流向分类"])
                if ta_sd_old.has("手机号"):
                    for row_no, r in _iter(ta_sd_old, ["手机号"]):
                        v = str(r.get("手机号") or "").strip()
                        if v in ("", "—", "-", "无", "/", "待补录"):
                            continue
                        if not (len(v) == 11 and v.isdigit()):
                            chk.add("WARN", "AIOPS-050", f"实训教练档案与排班库::行{row_no}::手机号",
                                    f"手机号格式异常：「{v}」", "")
                _assigned = sum(1 for _r in ta_sd_old.rows
                                if str(_r.get("招聘/培训导师") or "").strip() == "示例人员32")
                check_kpi(chk, book_ta, "实训教练档案与排班库", "本组累计招培总数", _assigned)
                check_workbook_health(chk, book_ta, "实训导师管理台账")

        if "02" in files and book_exp is not None and not _is_legacy(book_exp, "体验与跟单中枢"):
            check_workbook_health(chk, book_exp, "体验测评记录表")

        if target_label in ("现用两表", "现用三表"):
            check_live_extended(chk, book_stu, book_exp, book_ta,
                                read_sd, flow_detail, board_sd, dict_sd, ta_sd)

        # ---- 周度报告包形态（只提示，不阻断）----
        if "04" in files:
            b4 = _open(chk, files["04"], os.path.basename(files["04"]))
            n = len(b4.sheet_names) if b4 is not None else 0
            if b4 is not None:
                b4.close()
            if b4 is not None and n < 3:
                chk.add("WARN", "AIOPS-002", f"{os.path.basename(files['04'])}",
                        f"周度报告只有 {n} 个 sheet，通常应 ≥3（总览/华东分部/华南分部）", "")
    finally:
        for b in (book_stu, book_exp, book_ta):
            if b is not None:
                b.close()

    for code, label in (("AIOPS-011", "公式错误"), ("AIOPS-012", "下拉与公式连续"),
                        ("AIOPS-020", "唯一性"), ("AIOPS-021", "必填"),
                        ("AIOPS-030", "枚举"), ("AIOPS-040", "外键"),
                        ("AIOPS-041", "复盘追踪"), ("AIOPS-043", "实训教练外键/错字"),
                        ("AIOPS-050", "数值域"), ("AIOPS-051", "中枢重算"),
                        ("AIOPS-060", "日期")):
        chk.overflow(code, label)

    if cross_base:
        from cross_checks import run_cross
        run_cross(chk, cross_base, files=files)

    if chk.skipped:
        detail = "；".join(f"{c} {why}" for c, why in sorted(chk.skipped.items()))
        hist = bool(re.match(r"^\d{4}-\d{2}-\d{2}$", chk.target or ""))
        chk.add("INFO" if hist else "WARN", "AIOPS-080", "断言执行情况",
                (f"{len(chk.skipped)} 项断言因历史包结构不支持未能执行（历史存档，不影响现用数据）"
                 if hist else
                 f"{len(chk.skipped)} 项断言因取数缺失未能执行（不是通过）"),
                detail)
    return chk.issues


def discover_live(base: str) -> dict[str, str]:
    """支持直接传入含 xlsx 的数据目录（--data-dir）或传统 samples/ 工作区根目录。"""
    if os.path.isfile(os.path.join(base, "成员实训台账.xlsx")) or os.path.isfile(
        os.path.join(base, "体验测评记录表.xlsx")
    ):
        d = base
    else:
        d = os.path.join(base, "samples")
    res = {
        "01": os.path.join(d, "成员实训台账.xlsx"),
        "02": os.path.join(d, "体验测评记录表.xlsx"),
    }
    p_ta = os.path.join(d, "实训导师管理台账.xlsx")
    if os.path.isfile(p_ta):
        res["03"] = p_ta
    return res


def discover_packs(base: str) -> dict[str, dict[str, str]]:
    root = os.path.join(base, "exchange", "out", "周月年报成品", "周度报告包")
    out = {}
    if not os.path.isdir(root):
        return out
    for name in sorted(os.listdir(root)):
        d = os.path.join(root, name)
        if os.path.isdir(d) and name[:4].isdigit():
            files = find_by_prefix(d, ["01", "02", "03", "04"])
            if files:
                out[name] = files
    return out
