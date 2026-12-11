#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""口径与勾稽断言（批次 3）

在批次 1「结构断言」之上，只做台账里点名的两条最常错的口径重算：
  1. 课时公式 `ceil(单元数 ÷ 每节单元数) + 2~4 节复习` 的重算比对（AIOPS-100/101）
  2. 体验成功率分母只算已到访、成功取表内机器判（AIOPS-110）
另加 10 月人工核对汇总做金标准复核（AIOPS-120）。

判准全部来自 rules.yaml，本文件不硬编码任何业务阈值。
口径冲突项（rules.yaml 的 conflicts）一律不写成断言——不自行择一。

全程只读，不改动任何数据文件。默认不接入出报表流程，需显式 --logic。
"""
from __future__ import annotations

import datetime
import math
import os
import re

import yaml

from loader import Book, norm, parse_date, parse_number
from schema_checks import Checker, _iter, _num

from loader import resolve_rules_path

HERE = os.path.dirname(os.path.abspath(__file__))
RULES_PATH = resolve_rules_path()

EXP_SHEET = "体验与跟单中枢"
EXP_CANDIDATES = ["序号", "成员姓名", "体验日期"]

# "15~17节 (140单元/节)" / "15-17 节（140 单元/节）"
PLAN_RE = re.compile(r"(\d+)\s*[~～\-–]\s*(\d+)\s*节.*?(\d+)\s*词\s*/\s*节")


def load_rules(path: str | None = None) -> dict:
    p = resolve_rules_path(path)
    with open(p, "r", encoding="utf-8") as f:
        return yaml.safe_load(f) or {}


def _banner(book: Book, sheet: str, label: str, max_scan: int = 8):
    """读横幅标签正下方的单元格，返回 (数值, 原文)。

    比 Book.kpi 宽松：用子串匹配，兼容「📅 待到访预约」这类带 emoji 的标签。
    """
    if not book.has_sheet(sheet):
        return None, None
    ws = book._wb_values[sheet]
    banner = list(ws.iter_rows(min_row=1, max_row=min(max_scan, ws.max_row),
                               values_only=True))
    key = norm(label)
    for r, row in enumerate(banner):
        for c, cell in enumerate(row):
            if cell is None:
                continue
            if key and key in norm(cell) and r + 1 < len(banner):
                nxt = banner[r + 1]
                below = nxt[c] if c < len(nxt) else None
                return parse_number(below), below
    return None, None


PENDING_MARKS = ("⏳", "📅", "待体验")


def _is_pending(v) -> bool:
    """待到访判定：兼容 ⏳ / 📅 / 「待体验」三种写法。

    2026-11-19 实测：表内用「📅 待体验」，旧逻辑只认 ⏳，
    导致待体验行被算进已到访，成功率被拉低（72.7% vs 横幅 75.0%）。
    """
    s = str(v or "").strip()
    return any(m in s for m in PENDING_MARKS)


def _is_success(v) -> bool:
    return str(v or "").strip().startswith("✅")


def _expected_per_lesson(mins, tiers: list, fallback: int):
    """体验用时 → 每节单元数。上界包含，见 rules.yaml 冲突 C-04（待确认）。"""
    if mins is None:
        return None
    for t in tiers:
        if mins <= float(t["max_min"]):
            return int(t["words_per_lesson"])
    return int(fallback)


# ---------------------------------------------------------------- AIOPS-100/101
def check_lesson_formula(chk: Checker, sd, rules: dict):
    """把「SOP预估节数」字符串按 ceil(单元数÷每节单元数)+[2,4] 重算一遍。"""
    cfg = rules["logic_assertions"]
    tiers = cfg["speed_tiers"]["tiers"]
    fallback = cfg["speed_tiers"]["fallback_words_per_lesson"]
    f = cfg["lesson_formula"]
    lo_rev, hi_rev = int(f["review_min"]), int(f["review_max"])

    if sd is None:
        chk.skip("AIOPS-100", "课时公式重算", "体验表为旧结构或缺表头")
        return
    needed = ["SOP预估节数", "课程包总单元数"]
    missing = [c for c in needed if not sd.has(c)]
    if missing:
        chk.skip("AIOPS-100", "课时公式重算", f"缺列：{'、'.join(missing)}")
        return

    checked = 0
    for row_no, r in _rows(sd):
        plan = str(r.get("SOP预估节数") or "").strip()
        if not plan or plan in ("—", "-", "待体验"):
            continue
        m = PLAN_RE.search(plan)
        if not m:
            chk.add("WARN", "AIOPS-100", f"{EXP_SHEET}::行{row_no}::SOP预估节数",
                    f"无法解析区间：「{plan}」", "应形如 15~17节 (140单元/节)")
            continue
        shown_lo, shown_hi, per = int(m.group(1)), int(m.group(2)), int(m.group(3))
        words = parse_number(r.get("课程包总单元数"))
        if words is None or per <= 0:
            chk.skip("AIOPS-100", "课时公式重算", f"行{row_no} 单元数或每节单元数读不到")
            continue
        base = math.ceil(words / per)
        exp_lo, exp_hi = base + lo_rev, base + hi_rev
        checked += 1
        if (shown_lo, shown_hi) != (exp_lo, exp_hi):
            chk.add("ERROR", "AIOPS-100", f"{EXP_SHEET}::行{row_no}::SOP预估节数",
                    f"区间 {shown_lo}~{shown_hi} 节 ≠ 重算 {exp_lo}~{exp_hi} 节"
                    f"（{words:.0f} 词 ÷ {per} 单元/节 → ceil {base} + {lo_rev}~{hi_rev}）",
                    "成交前只报区间；若报名后已定复习节数，本项应改为单值校验")

        # 每节单元数是否与体验用时档位一致（C-04 边界未裁决，只报 WARN）
        mins = parse_number(r.get("用时MIN"))
        expect_per = _expected_per_lesson(mins, tiers, fallback)
        if expect_per is not None and expect_per != per:
            chk.add("ERROR", "AIOPS-101", f"{EXP_SHEET}::行{row_no}::SOP预估节数",
                    f"用时 {mins:g} 分按档位应取 {expect_per} 单元/节，表内用 {per} 单元/节",
                    "档位按上界包含映射（C-04 已于 2026-11-27 裁决）")
    if checked == 0:
        chk.skip("AIOPS-100", "课时公式重算", "没有可复算的行")


def _rows(sd):
    for i, row in enumerate(sd.rows):
        yield sd.row_no(i), row


# ---------------------------------------------------------------- AIOPS-110
def check_experience_kpi(chk: Checker, book: Book, sd, rules: dict):
    """横幅 ↔ 明细对账；分母只算已到访，成功取表内机器判。"""
    if sd is None:
        chk.skip("AIOPS-110", "体验横幅对账", "体验表为旧结构或缺表头")
        return
    if not sd.has("SOP体验成功"):
        chk.skip("AIOPS-110", "体验横幅对账", "缺「SOP体验成功」机器判定列")
        return

    rows = [r for r in sd.rows if r.get("成员姓名") not in (None, "")]
    # 外校支援（华北区 / 北区 等）只做跟单与建档，不进任何体验统计口径
    # （规范基准「成员类型 · 外校支援」）；无该列的旧包不筛，行为不变。
    if sd.has("生源归属"):
        rows = [r for r in rows if str(r.get("生源归属") or "").strip() != "外校支援"]
    total = len(rows)
    pending = sum(_is_pending(r.get("SOP体验成功")) for r in rows)
    arrived = total - pending
    success = sum(_is_success(r.get("SOP体验成功")) for r in rows)
    signed = sum(str(r.get("是否成交") or "").strip() == "是" for r in rows)

    def compare(label, expect, level="ERROR"):
        value, raw = _banner(book, EXP_SHEET, label)
        if value is None:
            chk.add("WARN", "AIOPS-110", f"{EXP_SHEET}::横幅「{label}」",
                    "横幅指标读不到数值", "横幅被改结构或合并单元格位置变了")
            return
        if abs(value - expect) > 1e-6:
            chk.add(level, "AIOPS-110", f"{EXP_SHEET}::横幅「{label}」",
                    f"横幅 {value:g}（原文「{raw}」）≠ 明细重算 {expect:g}",
                    "分母口径见 rules.yaml GF-02/GF-03")

    compare("累计登记总人数", total)
    compare("已到访体验场次", arrived)
    compare("累计成交人数", signed)
    compare("📅 待到访预约", pending)

    # 成功率：分母按基准「只算已到访」，不用 metrics.md 的「体验人数」
    if arrived > 0:
        rate, raw = _banner(book, EXP_SHEET, "真实体验成功率")
        if rate is None:
            chk.add("WARN", "AIOPS-110", f"{EXP_SHEET}::横幅「真实体验成功率」",
                    "横幅指标读不到数值", "")
        else:
            expect_rate = round(success / arrived * 100, 1)
            if abs(rate - expect_rate) > 0.06:
                chk.add("ERROR", "AIOPS-110", f"{EXP_SHEET}::横幅「真实体验成功率」",
                        f"横幅 {rate:g}%（原文「{raw}」）≠ 机器判成功 {success} ÷ 已到访 {arrived}"
                        f" = {expect_rate:g}%",
                        "待体验不计入分母；档案手工勾不可作准，见 rules.yaml GF-02/GF-03")
    else:
        chk.skip("AIOPS-110", "体验成功率", "已到访场次为 0")

    # 成交率：C-01 已裁决（2026-11-20）—— 分母用「体验成功人数」，
    # 依据「项目规范基准·汇报口径」；metrics.md 的「÷体验人数」不采纳。
    if success > 0:
        rate, raw = _banner(book, EXP_SHEET, "成交率(成交÷成功)")
        if rate is None:
            chk.add("WARN", "AIOPS-110", f"{EXP_SHEET}::横幅「成交率(成交÷成功)」",
                    "横幅指标读不到数值", "横幅被改结构或合并单元格位置变了")
        else:
            expect_rate = round(signed / success * 100, 1)
            if abs(rate - expect_rate) > 0.06:
                chk.add("ERROR", "AIOPS-110", f"{EXP_SHEET}::横幅「成交率(成交÷成功)」",
                        f"横幅 {rate:g}%（原文「{raw}」）≠ 成交 {signed} ÷ 体验成功 {success}"
                        f" = {expect_rate:g}%",
                        "分母口径见 rules.yaml C-01 / 规范基准「汇报口径」；交定金算成交")
    else:
        chk.skip("AIOPS-110", "成交率", "体验成功人数为 0，无法计算")

    # 二次体验：以最近一次体验成绩为准（原主行覆写，旧成绩在备注留痕）
    if sd.has("现场情况与跟单备注"):
        n = sum("二次体验" in str(r.get("现场情况与跟单备注") or "") for r in rows)
        if n:
            chk.add("INFO", "AIOPS-110", f"{EXP_SHEET}::备注",
                    f"{n} 行备注含「二次体验」，主口径以最近一次体验成绩与机器判定为准，本层未改写任何值",
                    "见 rules.yaml GF-02")


# ---------------------------------------------------------------- AIOPS-120
def check_golden_standard(chk: Checker, book: Book, sd, rules: dict):
    """用 10 月已核对汇总复核重算逻辑，不是引入新口径。"""
    gs = rules["logic_assertions"]["golden_standard"]
    if sd is None or not sd.has("所属年月") or not sd.has("SOP体验成功"):
        chk.skip("AIOPS-120", "10月金标准", "缺所属年月或机器判定列")
        return
    period = str(gs["period"])
    rows = [r for r in sd.rows
            if r.get("成员姓名") not in (None, "")
            and str(r.get("所属年月") or "").strip() == period]
    actual = {
        "experience": len(rows),
        "success": sum(_is_success(r.get("SOP体验成功")) for r in rows),
        "signed": sum(str(r.get("是否成交") or "").strip() == "是" for r in rows),
    }

    _, raw = _banner(book, EXP_SHEET, "10月体验/成功/成交")
    nums = [int(x) for x in re.findall(r"\d+", str(raw or ""))]
    if len(nums) < 3:
        chk.add("WARN", "AIOPS-120", f"{EXP_SHEET}::横幅「10月体验/成功/成交」",
                f"横幅三项读不全（原文「{raw}」）", "")
        return

    expected = gs["values"]
    banner = {"experience": nums[0], "success": nums[1], "signed": nums[2]}
    for key, label in (("experience", "体验"), ("success", "成功"), ("signed", "成交")):
        if actual[key] != expected[key] or banner[key] != expected[key]:
            chk.add("ERROR", "AIOPS-120", f"{EXP_SHEET}::{period} {label}",
                    f"金标准 {expected[key]} / 明细重算 {actual[key]} / 横幅 {banner[key]} 不一致",
                    f"金标准来源：{gs['source']}；{gs['limitation']}")


# ---------------------------------------------------------------- 入口
# ---------------------------------------------------------------- 判定类（AIOPS-047/048/049）
def check_experience_judgment(chk: Checker, sd, rules: dict):
    """AIOPS-047 体验成功判定重算。

    判定规则此前只写在体验表的 R 列公式里，改公式无任何独立物可发现。
    这里按 rules.yaml 的 judgment_rules.experience_success 逐行重算并比对。
    """
    cfg = rules.get("judgment_rules", {}).get("experience_success")
    if not cfg:
        chk.skip("AIOPS-047", "体验判定", "rules.yaml 缺 judgment_rules.experience_success")
        return
    wrong_col = "踩坑数" if (sd is not None and sd.has("踩坑数")) else "踩坑数"
    need = ["用时MIN", wrong_col, "SOP体验成功"]
    if sd is None or any(not sd.has(c) for c in need):
        chk.skip("AIOPS-047", "体验判定", "缺用时/踩坑/判定列")
        return

    fast, slow = cfg["fast"], cfg["slow"]
    checked = bad = 0
    for row_no, r in _iter(sd, need):
        mins, wrong = _num(r.get("用时MIN")), _num(r.get(wrong_col))
        got = str(r.get("SOP体验成功") or "").strip()
        if not got:
            continue
        if mins is None or wrong is None:
            expect = cfg["expect_pending"]
        elif (mins <= fast["max_min"] and wrong <= fast["max_wrong"]) or \
             (mins <= slow["max_min"] and wrong == slow["max_wrong"]):
            expect = cfg["expect_true"]
        else:
            expect = cfg["expect_false"]

        if expect == cfg["expect_true"]:
            ok = "✅" in got
        elif expect == cfg["expect_false"]:
            ok = "❌" in got
        else:
            ok = "待体验" in got or "⏳" in got
        checked += 1
        if not ok:
            bad += 1
            chk.add("ERROR", "AIOPS-047", f"{sd.sheet}::行{row_no}::SOP体验成功",
                    f"表内「{got}」≠ 按规则重算「{expect}」"
                    f"（用时 {mins if mins is not None else '空'} 分、踩坑 {wrong if wrong is not None else '空'}）",
                    "判定阈值见 rules.yaml judgment_rules.experience_success；先查 R 列公式是否被改")

    if not checked:
        chk.skip("AIOPS-047", "体验判定", "没有可比对的判定行")
    elif not bad:
        chk.add("INFO", "AIOPS-047", f"{sd.sheet}::SOP体验成功",
                f"{checked} 行判定与规则重算一致", "")


def check_completion_judgment(chk: Checker, read_sd, rules: dict):
    """AIOPS-048 结课状态判定重算（三态：是 / 否 / 留空）。"""
    cfg = rules.get("judgment_rules", {}).get("completion")
    books = rules.get("logic_assertions", {}).get("word_books", {})
    hpd = rules.get("judgment_rules", {}).get("cost_per_hour", {}).get("hours_per_day", 8)
    if not cfg:
        chk.skip("AIOPS-048", "结课判定", "rules.yaml 缺 judgment_rules.completion")
        return
    need = ["成员姓名", "报名课程包", "已上新课(h)", "已上复习(h)", "剩余新课(h)",
            "真实预计结课", "结课确认"]
    if read_sd is None or any(not read_sd.has(c) for c in need):
        chk.skip("AIOPS-048", "结课判定", "成员交付台账缺列")
        return

    checked = bad = 0
    for row_no, r in _iter(read_sd, need):
        name = str(r.get("成员姓名") or "").strip()
        if not name:
            continue
        left = _num(r.get("剩余新课(h)"))
        if left is None or left > 0:
            continue                      # 剩余新课未清零时不判结课
        lib = str(r.get("报名课程包") or "").strip()
        days = books.get(lib, {}).get("days")
        if not days:
            continue
        done = (_num(r.get("已上新课(h)")) or 0) + (_num(r.get("已上复习(h)")) or 0)
        std = days * hpd
        manual = str(r.get("结课确认") or "").strip()

        if manual == cfg["manual_yes"]:
            expect = cfg["expect_graduated"]
        elif manual == cfg["manual_no"]:
            expect = cfg["expect_pending"]
        else:
            expect = cfg["expect_graduated"] if done >= std else cfg["expect_pending"]

        got = str(r.get("真实预计结课") or "").strip()
        checked += 1
        if expect not in got:
            bad += 1
            chk.add("ERROR", "AIOPS-048", f"成员交付台账::行{row_no}::{name}",
                    f"结课状态「{got}」≠ 按规则重算「{expect}」"
                    f"（已耗 {done:g}h / 标准工期 {std:g}h，人工确认「{manual or '空'}」）",
                    "判定链见 rules.yaml judgment_rules.completion")

    if not checked:
        chk.skip("AIOPS-048", "结课判定", "没有剩余新课已清零的成员行")
    elif not bad:
        chk.add("INFO", "AIOPS-048", "成员交付台账::真实预计结课",
                f"{checked} 名结课成员状态与规则重算一致", "")


def check_cost_per_hour(chk: Checker, zb_path, rules: dict):
    """AIOPS-049 每小时用量核算 = 实付 ÷ (标准工期天数 × 8)，并核对标准工期天数与课程包表一致。"""
    cfg = rules.get("judgment_rules", {}).get("cost_per_hour")
    books = rules.get("logic_assertions", {}).get("word_books", {})
    if not cfg:
        chk.skip("AIOPS-049", "用量核算单价", "rules.yaml 缺 judgment_rules.cost_per_hour")
        return
    if not zb_path or not os.path.exists(zb_path):
        chk.skip("AIOPS-049", "用量核算单价", "当月周度报告不存在")
        return
    # 计算器单价是公式，openpyxl 保存后缓存为空 → 先重算副本再读
    try:
        from cross_checks import _cache_empty, _recalc
        if _cache_empty(zb_path):
            alt = _recalc(zb_path)
            if alt:
                zb_path = alt
    except Exception:
        pass
    try:
        book = Book(zb_path)
        sd = book.sheet("实训单价核算表", candidates=["序号", "分部", "成员姓名"])
    except Exception as e:
        chk.skip("AIOPS-049", "用量核算单价", f"计算器页打不开：{type(e).__name__}")
        return
    if sd is None:
        chk.skip("AIOPS-049", "用量核算单价", "找不到《实训单价核算表》页")
        return

    hpd = cfg["hours_per_day"]
    tol = cfg["tolerance_yuan"]
    need = ["成员姓名", "实付金额(元)", "内部标准工期天数", "每小时用量核算(元/h)"]
    checked = bad = 0
    try:
        for row_no, r in _iter(sd, need):
            name = str(r.get("成员姓名") or "").strip()
            pay, days = _num(r.get("实付金额(元)")), _num(r.get("内部标准工期天数"))
            got = _num(r.get("每小时用量核算(元/h)"))
            if not name or not pay or not days:
                continue
            expect = pay / (days * hpd)
            checked += 1
            if got is None:
                chk.add("WARN", "AIOPS-049", f"计算器::行{row_no}::{name}",
                        "每小时用量核算无缓存值，无法比对", "用 WPS 重算后复跑")
                continue
            if abs(expect - got) > tol:
                bad += 1
                chk.add("ERROR", "AIOPS-049", f"计算器::行{row_no}::{name}",
                        f"每小时用量核算 {got:.2f} ≠ 实付 {pay:g} ÷ ({days:g}天×{hpd}h) = {expect:.2f}",
                        "单价口径：实付 ÷ 标准工期总时；标准工期天数错会让整套用量核算偏离")
            lib = str(r.get("报名课程包") or "").strip()
            book_days = books.get(lib, {}).get("days")
            if lib and book_days and abs(days - book_days) > 0.5:
                bad += 1
                chk.add("ERROR", "AIOPS-049", f"计算器::行{row_no}::{name}::内部标准工期天数",
                        f"{lib} 填 {days:g} 天 ≠ 课程包定稿 {book_days} 天",
                        "标准工期天数应等于 rules.yaml word_books 的 days")
    finally:
        book.close()

    if not checked:
        chk.skip("AIOPS-049", "用量核算单价", "计算器没有可核对的成员行")
    elif not bad:
        chk.add("INFO", "AIOPS-049", "实训单价核算表",
                f"{checked} 名成员单价与口径一致", "")


def _fmt_0_1(val: float) -> str:
    """对齐 Excel TEXT(x, "0.#") 格式：整数不带小数点，非整数保留一位小数。"""
    r = round(val, 1)
    if abs(r - round(r)) < 1e-6:
        return str(int(round(r)))
    return f"{r:.1f}"


def check_sop_diagnosis(chk: Checker, read_sd, rules: dict):
    """AIOPS-053 成员交付台账 Z 列「SOP综合交付诊断」重算校验。

    将 Z7 公式逻辑独立用 Python 重算并与缓存值比对，防止公式误改或漏拖。
    """
    books = rules.get("logic_assertions", {}).get("word_books", {})
    hpd = rules.get("judgment_rules", {}).get("cost_per_hour", {}).get("hours_per_day", 8)
    if read_sd is None:
        chk.skip("AIOPS-053", "SOP综合交付诊断", "缺《成员交付台账》")
        return
    rev_col = "复习正确率(复盘联动)" if read_sd.has("复习正确率(复盘联动)") else "复习正确率"
    need = ["成员姓名", "报名课程包", "已上新课(h)", "已上复习(h)", "实际速度(单元/h)",
            "真实预计结课", "工期状态判定", "学后检测率", rev_col, "SOP综合交付诊断"]
    missing = [c for c in need if not read_sd.has(c)]
    if missing:
        chk.skip("AIOPS-053", "SOP综合交付诊断", f"成员交付台账缺列：{'、'.join(missing)}")
        return

    checked = bad = 0
    for row_no, r in _iter(read_sd, ["成员姓名", "SOP综合交付诊断"]):
        name = str(r.get("成员姓名") or "").strip()
        got = str(r.get("SOP综合交付诊断") or "").strip()
        if not name or not got:
            continue
        lib = str(r.get("报名课程包") or "").strip()
        u_val = str(r.get("真实预计结课") or "").strip()
        v_val = str(r.get("工期状态判定") or "").strip()
        n_h = _num(r.get("已上新课(h)")) or 0.0
        o_h = _num(r.get("已上复习(h)")) or 0.0
        q_spd = _num(r.get("实际速度(单元/h)")) or 0.0
        w_acc = _num(r.get("学后检测率")) or 0.0
        x_rev = _num(r.get(rev_col)) or 0.0

        if u_val == "已结课":
            expect = ("🎓 已结课 · ⚠️复习正确率低需盯防"
                      if (x_rev > 0 and x_rev < 0.85) else "🎓 已优质结课")
        elif u_val == "待结课":
            days = (books.get(lib, {}) or {}).get("days")
            if not days:
                continue
            std = float(days) * float(hpd)
            done = n_h + o_h
            if done >= std:
                expect = "⏳ 待结课 · 课时已满，待确认"
            else:
                expect = f"⏳ 待结课 · 差{_fmt_0_1(std - done)}h 未上完"
        elif abs(n_h) < 1e-9:
            expect = "⏳ 未开课"
        elif (w_acc > 0 and w_acc < 0.85) or (x_rev > 0 and x_rev < 0.85) or (q_spd > 0 and q_spd < 35):
            parts = []
            if q_spd > 0 and q_spd < 42:
                parts.append("速度偏慢")
            if x_rev > 0 and x_rev < 0.85:
                parts.append("复习率<85%")
            if w_acc > 0 and w_acc < 0.85:
                parts.append("检测<85%")
            expect = "🚨 需介入：" + " ".join(parts)
        elif "延期" in v_val:
            expect = "⏳ 质量达标 · 工期延期需加课"
        else:
            expect = "🌟 可按期优质结课"

        checked += 1
        hist = bool(_HIST_TARGET.match(chk.target or ""))
        if got != expect.strip():
            bad += 1
            chk.add("INFO" if hist else "ERROR", "AIOPS-053", f"成员交付台账::行{row_no}::{name}::Z列",
                    f"表内诊断「{got}」≠ 重算「{expect.strip()}」"
                    + ("（历史快照旧公式口径，不影响现用数据）" if hist else ""),
                    "" if hist else "核对 Z 列公式（已结课/待结课/未开课/需介入/延期/可按期）")

        # 同步校验 M-12 V 列「工期状态判定」与 U-I 差值一致（U 已缓存则不受 TODAY() 影响）
        if v_val:
            if u_val == "已结课":
                exp_v = "🎓 已结课"
            elif u_val == "待结课":
                exp_v = "⏳ 待结课"
            else:
                u_d = parse_date(r.get("真实预计结课"))
                i_d = parse_date(r.get("原定结课日"))
                if u_d is None or i_d is None:
                    exp_v = "待补排期"
                elif u_d == i_d:
                    exp_v = "✅ 精准按期"
                elif u_d < i_d:
                    exp_v = f"✅ 按期/提前{(i_d - u_d).days}天"
                else:
                    exp_v = f"⚠️ 延期 {(u_d - i_d).days} 天"
            if v_val != exp_v:
                bad += 1
                chk.add("INFO" if hist else "ERROR", "AIOPS-053", f"成员交付台账::行{row_no}::{name}::V列",
                        f"工期判定「{v_val}」≠ 按 U-I 重算「{exp_v}」"
                        + ("（历史快照旧公式口径，不影响现用数据）" if hist else ""),
                        "" if hist else "核对 V 列公式（M-12 结课日期工期比对）")

    if not checked:
        chk.skip("AIOPS-053", "SOP综合交付诊断", "无有效 Z 列诊断值可比对")
    elif not bad:
        chk.add("INFO", "AIOPS-053", "成员交付台账::SOP综合交付诊断",
                f"{checked} 名成员 Z 列诊断与公式重算一致", "")


def check_operational_health(chk: Checker, exp_sd, read_sd, daka_sd, flow_sd, rules: dict):
    """AIOPS-130 已激活的 15 项指标（8 项 ready + 7 项 partial: M-11/12/19/22/24/25/26）非阻断经营健康度巡检。

    全部判准从 rules.yaml rules[] 动态读取，不硬编码阈值，不产出 ERROR。
    """
    metrics_cfg = {m["id"]: m for m in rules.get("rules", []) if isinstance(m, dict) and "id" in m}
    books = rules.get("logic_assertions", {}).get("word_books", {})
    summaries: list[str] = []
    cur_ym = datetime.date.today().strftime("%Y-%m")
    is_vacation = datetime.date.today().month in (1, 2, 7, 8)

    def _cond(mid: str, key: str, default=None):
        for c in metrics_cfg.get(mid, {}).get("conditions", []):
            if key in c:
                return c[key]
        return default

    # M-09 体验成交率（对齐规范基准 & C-01：成交人数 ÷ 体验成功人数 × 100%，剔除外校支援）
    if exp_sd is not None and exp_sd.has("SOP体验成功") and exp_sd.has("是否成交"):
        success = signed = 0
        for _, r in _iter(exp_sd, ["成员姓名"]):
            if exp_sd.has("生源归属") and str(r.get("生源归属") or "").strip() == "外校支援":
                continue
            if _is_pending(r.get("SOP体验成功")):
                continue
            if _is_success(r.get("SOP体验成功")):
                success += 1
            if str(r.get("是否成交") or "").strip() == "是":
                signed += 1
        if success:
            rate = signed / success * 100.0
            risk_below = float(_cond("M-09", "below", 50))
            exc_at = float(_cond("M-09", "at", 70)) if len(metrics_cfg.get("M-09", {}).get("conditions", [])) >= 3 else 70.0
            for c in metrics_cfg.get("M-09", {}).get("conditions", []):
                if c.get("level") == "优秀":
                    exc_at = float(c.get("at", exc_at))
            tag = "🔴" if rate < risk_below else ("🟢" if rate >= exc_at else "🟡")
            summaries.append(f"{tag}M-09体验成交 {signed}/{success}({rate:.1f}%)")

    # M-13 实际背诵速度 / M-15 学后检测率 / M-16 复习正确率 / M-21 结课周期
    if read_sd is not None and read_sd.has("成员姓名"):
        rev_col = "复习正确率(复盘联动)" if read_sd.has("复习正确率(复盘联动)") else "复习正确率"
        spd_floor = 168.0
        for c in metrics_cfg.get("M-13", {}).get("conditions", []):
            if c.get("level") == "基础线":
                spd_floor = float(c.get("at", 168))
        det_floor = float(_cond("M-15", "below", 85))
        rev_floor = float(_cond("M-16", "below", 85))

        slow_stu, low_det, low_rev = [], [], []
        active_members = set()
        ungraduated_members = set()
        grad_members = set()
        grad_months = []
        over_biao_days = []
        low_retrain_acc = []
        retrain_acc_vals = []
        low_freq_plan = []
        delayed_end = []
        last_flow_date: dict[str, datetime.date] = {}
        retrain_stu_in_flow: set[str] = set()
        retrain_done = retrain_planned = retrain_done_cur = retrain_planned_cur = 0
        if flow_sd is not None and flow_sd.has("成员姓名") and flow_sd.has("日期"):
            for _, fr in _iter(flow_sd, ["成员姓名", "日期"]):
                fnm = str(fr.get("成员姓名") or "").strip()
                fd = parse_date(fr.get("日期"))
                ym = str(fr.get("年月") or "").strip()
                st = str(fr.get("完课状态") or "").strip()
                ct = str(fr.get("课程类型") or "").strip()
                if fnm and fd and "已完课" in st and ct != "阶段复盘":
                    if fnm not in last_flow_date or fd > last_flow_date[fnm]:
                        last_flow_date[fnm] = fd
                if fnm and ct == "阶段复盘":
                    retrain_stu_in_flow.add(fnm)
                    if "已完课" in st:
                        retrain_done += 1
                        if ym == cur_ym:
                            retrain_done_cur += 1
                    elif "预排" in st:
                        retrain_planned += 1
                        if ym == cur_ym:
                            retrain_planned_cur += 1

        for _, r in _iter(read_sd, ["成员姓名"]):
            nm = str(r.get("成员姓名") or "").strip()
            if not nm:
                continue
            status = str(r.get("真实预计结课") or "").strip()
            v_val = str(r.get("工期状态判定") or "").strip()
            spd_h = _num(r.get("实际速度(单元/h)"))
            if spd_h is not None and spd_h > 0:
                if spd_h * 4.0 < spd_floor and status != "已结课":
                    slow_stu.append(f"{nm}({spd_h * 4:.0f})")
            det = _num(r.get("学后检测率"))
            if det is not None and det > 0 and det * 100.0 < det_floor and status != "已结课":
                low_det.append(f"{nm}({det * 100:.0f}%)")
            rev = _num(r.get(rev_col))
            if rev is not None and rev > 0 and rev * 100.0 < rev_floor and status != "已结课":
                low_rev.append(f"{nm}({rev * 100:.0f}%)")
            if status != "已结课":
                ungraduated_members.add(nm)
                if (_num(r.get("已上新课(h)")) or 0) > 0:
                    active_members.add(nm)
                if status != "待结课":
                    plan_h = _num(r.get("每周计划(h)"))
                    if plan_h is not None and plan_h > 0:
                        freq = plan_h / 4.0
                        lo_f = 5.0 if is_vacation else 1.0
                        if freq < lo_f:
                            low_freq_plan.append(f"{nm}({freq:g}次)")
                    if "延期" in v_val:
                        delayed_end.append(f"{nm}({v_val.replace('⚠️ ', '')})")
            if status == "已结课":
                grad_members.add(nm)
                sd_start = parse_date(r.get("开始上课日"))
                sd_end = last_flow_date.get(nm) or parse_date(r.get("原定结课日"))
                if sd_start and sd_end and sd_end >= sd_start:
                    grad_months.append((nm, (sd_end - sd_start).days / 30.0))
                lib = str(r.get("报名课程包") or "").strip()
                b_days = (books.get(lib, {}) or {}).get("days")
                done_h = (_num(r.get("已上新课(h)")) or 0.0) + (_num(r.get("已上复习(h)")) or 0.0)
                if b_days and done_h > 0:
                    act_days = done_h / 8.0
                    if act_days > float(b_days):
                        over_biao_days.append(f"{nm}({act_days:.1f}>{b_days:g}天)")
                if rev is not None and rev > 0:
                    retrain_acc_vals.append(rev * 100.0)
                    r25_floor = float(_cond("M-25", "below", 80))
                    if rev * 100.0 < r25_floor:
                        low_retrain_acc.append(f"{nm}({rev * 100:.1f}%)")

        summaries.append(("🔴" if slow_stu else "🟢") + f"M-13速度<{spd_floor:g}单元/节:{len(slow_stu)}人" + (f"({'/'.join(slow_stu)})" if slow_stu else ""))
        summaries.append(("🔴" if low_det else "🟢") + f"M-15检测<{det_floor:g}%:{len(low_det)}人" + (f"({'/'.join(low_det)})" if low_det else ""))
        summaries.append(("🔴" if low_rev else "🟢") + f"M-16复习<{rev_floor:g}%:{len(low_rev)}人" + (f"({'/'.join(low_rev)})" if low_rev else ""))
        summaries.append(("🟡" if low_freq_plan else "🟢") + f"M-11周计划频次不足:{len(low_freq_plan)}人" + (f"({'/'.join(low_freq_plan)})" if low_freq_plan else ""))
        summaries.append(("🟡" if delayed_end else "🟢") + f"M-12预计延期:{len(delayed_end)}人" + (f"({'/'.join(delayed_end)})" if delayed_end else ""))

        # M-14 单生上课系数 & M-18 全员上课系数 & M-19 本月排期率
        if flow_sd is not None and active_members:
            cnt_by_stu: dict[str, int] = {nm: 0 for nm in active_members}
            sched_ungrad: set[str] = set()
            for _, fr in _iter(flow_sd, ["成员姓名"]):
                ym = str(fr.get("年月") or "").strip()
                fnm = str(fr.get("成员姓名") or "").strip()
                ct = str(fr.get("课程类型") or "").strip()
                if ym == cur_ym and ct != "阶段复盘":
                    if fnm in cnt_by_stu:
                        cnt_by_stu[fnm] += 1
                    if fnm in ungraduated_members:
                        sched_ungrad.add(fnm)
            zero_cnt = [nm for nm, c in cnt_by_stu.items() if c == 0]
            low_cnt = [f"{nm}({c})" for nm, c in cnt_by_stu.items() if c == 1]
            avg_k = sum(cnt_by_stu.values()) / len(active_members)
            tag14 = "🔴" if zero_cnt else ("🟡" if low_cnt else "🟢")
            summaries.append(f"{tag14}M-14本月单生系数:0次{len(zero_cnt)}人/1次{len(low_cnt)}人")
            tag18 = "🔴" if avg_k < 1 else ("🟡" if avg_k < 4 else "🟢")
            summaries.append(f"{tag18}M-18本月全员系数:{avg_k:.2f}次/人")
            if ungraduated_members:
                rate19 = len(sched_ungrad) / len(ungraduated_members) * 100.0
                r19_below = float(_cond("M-19", "below", 80))
                r19_exc = 90.0
                for c in metrics_cfg.get("M-19", {}).get("conditions", []):
                    if c.get("level") == "优秀":
                        r19_exc = float(c.get("at", 90))
                tag19 = "🔴" if rate19 < r19_below else ("🟢" if rate19 >= r19_exc else "🟡")
                miss19 = sorted(ungraduated_members - sched_ungrad)
                summaries.append(f"{tag19}M-19本月排期率:{len(sched_ungrad)}/{len(ungraduated_members)}({rate19:.1f}%)" + (f"[未排:{'/'.join(miss19)}]" if miss19 else ""))

        if grad_months:
            slow_grad = [f"{nm}({m:.1f}月)" for nm, m in grad_months if m > 3.0]
            tag21 = "🟡" if slow_grad else "🟢"
            summaries.append(f"{tag21}M-21已结周期>3月:{len(slow_grad)}/{len(grad_months)}人")

        if grad_members:
            tag22 = "🟡" if over_biao_days else "🟢"
            summaries.append(f"{tag22}M-22超标准工期天数:{len(over_biao_days)}/{len(grad_members)}人" + (f"({'/'.join(over_biao_days)})" if over_biao_days else ""))
            cov_cnt = len(grad_members & retrain_stu_in_flow)
            cov_rate = cov_cnt / len(grad_members) * 100.0
            r24_below = float(_cond("M-24", "below", 70))
            tag24 = "🔴" if cov_rate < r24_below else "🟢"
            miss24 = sorted(grad_members - retrain_stu_in_flow)
            summaries.append(f"{tag24}M-24阶段复盘覆盖:{cov_cnt}/{len(grad_members)}({cov_rate:.1f}%)" + (f"[待排:{'/'.join(miss24)}]" if miss24 else ""))
            if retrain_acc_vals:
                avg25 = sum(retrain_acc_vals) / len(retrain_acc_vals)
                r25_exc = 95.0
                for c in metrics_cfg.get("M-25", {}).get("conditions", []):
                    if c.get("level") == "优秀":
                        r25_exc = float(c.get("at", 95))
                tag25 = "🔴" if low_retrain_acc else ("🟢" if avg25 >= r25_exc else "🟡")
                summaries.append(f"{tag25}M-25阶段复盘正确率均值{avg25:.1f}%" + (f"[<80%:{'/'.join(low_retrain_acc)}]" if low_retrain_acc else ""))
            summaries.append(f"🟢M-26阶段复盘出勤:本月已完{retrain_done_cur}次/预排{retrain_planned_cur}次(累计已完{retrain_done}/预排{retrain_planned})")

    # M-17 周复习复盘次数（未结课已开课在读成员按周末集中/每日跟练不同下限；已结课在册按周统计周数据；未开课跳过）
    if daka_sd is not None and daka_sd.has("成员姓名") and daka_sd.has("周均复盘"):
        dorm_floor = 1.0
        non_dorm_floor = 5.0
        for c in metrics_cfg.get("M-17", {}).get("conditions", []):
            if c.get("when") == "周末集中生":
                dorm_floor = float(c.get("floor", 1))
            elif c.get("when") == "每日跟练成员":
                non_dorm_floor = float(c.get("floor", 5))
        miss_dk = []
        grad_weekly = []
        done_col = next((c for c in ("实复盘天(自动)", "实复盘天") if daka_sd.has(c)), None)
        tot_row = next(
            (rn for rn, rr in zip(daka_sd.row_nums, daka_sd.rows)
             if "合计" in str(rr.get("序号") or "")),
            None,
        )
        for row_no, r in _iter(daka_sd, ["成员姓名"]):
            if tot_row is not None and row_no >= tot_row:
                break
            nm = str(r.get("成员姓名") or "").strip()
            judge = str(r.get("SOP复盘判定(自动分档)") or "").strip()
            if not nm:
                continue
            if "已结课" in judge:
                done_cnt = _num(r.get(done_col)) if done_col else None
                if done_cnt is not None:
                    val_str = f"{int(done_cnt)}" if done_cnt.is_integer() else f"{done_cnt:g}"
                    grad_weekly.append(f"{nm}{val_str}次")
                continue
            if judge == "未开课":
                continue
            wk = _num(r.get("周均复盘"))
            if wk is None:
                continue
            dorm = str(r.get("学习模式") or "").strip()
            fl = dorm_floor if dorm == "周末集中" else non_dorm_floor
            if wk < fl:
                miss_dk.append(f"{nm}({wk:g}<{fl:g})")
        tag17 = "🔴" if miss_dk else "🟢"
        grad_note = f"；在册已结课周数据:{'/'.join(grad_weekly)}" if grad_weekly else ""
        summaries.append(
            f"{tag17}M-17周复盘不达标:{len(miss_dk)}人"
            + (f"({'/'.join(miss_dk)})" if miss_dk else "")
            + grad_note
        )

    if summaries:
        chk.add("INFO", "AIOPS-130", "经营健康度巡检(15项指标: 8 ready + 7 partial)",
                " ｜ ".join(summaries), "")


def _weekly_from_files(files: dict, base: str | None = None):
    """找当月周度报告。优先取周度报告包内 04 文件，其次按显式 base 定位，避免 files 指向临时副本或目录层数偏差。"""
    p04 = files.get("04")
    if p04 and os.path.exists(p04):
        return p04
    if not base:
        p = files.get("01") or files.get("02")
        if not p:
            return None
        cur = os.path.dirname(os.path.abspath(p))
        # 从 samples/*.xlsx 向上定位工作区根目录（包含 samples/）
        for _ in range(4):
            if os.path.isdir(os.path.join(cur, "samples")):
                base = cur
                break
            cur = os.path.dirname(cur)
        if not base:
            return None
    month = datetime.date.today().month
    for cand in (
        os.path.join(base, f"{month}月周度报告.xlsx"),
        os.path.join(base, "周度报告.xlsx"),
        os.path.join(base, "samples", "_周度报告", "周度报告", f"{month}月周度报告.xlsx"),
    ):
        if os.path.exists(cand):
            return cand
    if os.path.isdir(base):
        for fn in sorted(os.listdir(base)):
            if fn.endswith("周度报告.xlsx") and not fn.startswith("~$"):
                return os.path.join(base, fn)
    return None


def run_logic(target_label: str, files: dict, rules: dict | None = None,
              base: str | None = None) -> list:
    """对一组文件跑批次 3 断言。老结构整期跳过并留痕，不静默当通过。"""
    chk = Checker(target_label)
    rules = rules or load_rules()
    path = files.get("02")
    if not path or not os.path.exists(path):
        chk.skip("AIOPS-100", "批次3", "缺 02 体验表")
        return _finish(chk)

    try:
        book = Book(path)
    except Exception as e:
        chk.add("ERROR", "AIOPS-001", f"{os.path.basename(path)}",
                f"批次 3 无法打开体验表：{type(e).__name__}", "")
        return _finish(chk)

    try:
        if not book.has_sheet(EXP_SHEET):
            chk.add("INFO", "AIOPS-002", os.path.basename(path),
                    "体验表为旧结构（分分部宽表），批次 3 整体不覆盖",
                    "归档期数据；需回溯校验时另做旧结构适配器")
            return _finish(chk)
        sd = book.sheet(EXP_SHEET, candidates=EXP_CANDIDATES)
        if sd is None:
            chk.add("WARN", "AIOPS-003", f"{os.path.basename(path)}::{EXP_SHEET}",
                    "表头行定位失败，批次 3 跳过", "确认表是否被整体重构")
            return _finish(chk)
        check_lesson_formula(chk, sd, rules)
        check_experience_kpi(chk, book, sd, rules)
        check_golden_standard(chk, book, sd, rules)
        check_experience_judgment(chk, sd, rules)
    finally:
        book.close()

    # AIOPS-048 结课判定 & AIOPS-053 SOP综合交付诊断：走《成员实训台账·成员交付台账》
    stu = files.get("01")
    sb = None
    read_sd = daka_sd = flow_sd = None
    if stu and os.path.exists(stu):
        try:
            sb = Book(stu)
            read_sd = sb.sheet("成员交付台账", candidates=["序号", "分部", "成员姓名"])
            daka_sd = sb.sheet("复盘追踪", candidates=["序号", "成员姓名"])
            flow_sd = sb.sheet("排期与用量流水", candidates=["日期", "成员姓名", "时长h"])
            check_completion_judgment(chk, read_sd, rules)
            check_sop_diagnosis(chk, read_sd, rules)
        except Exception as e:
            chk.skip("AIOPS-048", "结课判定", f"成员交付台账打不开：{type(e).__name__}")
    else:
        chk.skip("AIOPS-048", "结课判定", "缺 01 上课表")

    # AIOPS-049 用量核算单价：走当月周度报告的《实训单价核算表》
    check_cost_per_hour(chk, _weekly_from_files(files, base), rules)

    # AIOPS-130 非阻断经营健康度巡检（覆盖 8 项已激活 ready M-* 指标）
    try:
        eb = Book(path)
        exp_sd_ro = eb.sheet(EXP_SHEET, candidates=EXP_CANDIDATES) if eb.has_sheet(EXP_SHEET) else None
        check_operational_health(chk, exp_sd_ro, read_sd, daka_sd, flow_sd, rules)
        eb.close()
    except Exception:
        pass
    finally:
        if sb:
            sb.close()

    return _finish(chk)


_HIST_TARGET = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def _finish(chk: Checker) -> list:
    """沿用批次 1 的底线：没跑成的断言必须留痕，不能算通过。

    历史周度报告包（target 为 YYYY-MM-DD）按 INFO 留痕：那是当年表结构不支持这些
    断言，既不是数据错、也不影响现用数据；现用三表仍报 WARN。
    """
    if chk.skipped:
        detail = "；".join(f"{c} {why}" for c, why in sorted(chk.skipped.items()))
        hist = bool(_HIST_TARGET.match(chk.target or ""))
        chk.add("INFO" if hist else "WARN", "AIOPS-080", "批次3断言执行情况",
                (f"{len(chk.skipped)} 项因历史包结构不支持未能执行（历史存档，不影响现用数据）"
                 if hist else
                 f"{len(chk.skipped)} 项因取数缺失或口径未裁决未能执行（不是通过）"),
                detail)
    return chk.issues
