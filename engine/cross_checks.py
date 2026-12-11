# -*- coding: utf-8 -*-
"""批次 5 · 三方勾稽 + 环比异动。判准见 rules.yaml 的 cross_assertions。

三方：当月周度报告（11 月起新结构） ↔ 体验测评记录表 ↔ 排期与用量流水。

两条硬约束（都是为了避免假阳性）：
1. 只比对已结束的周期——周结束日 < 今天、月结束日 < 今天。进行中的周/月一律跳过，
   否则每个周一都会报「体验断档」。
2. 当天及以后的排期不计入课时——「已完课」在表里按日期判，凌晨会把当天下午的课
   也算成已上；勾稽只认 日期 < 今天，与周度报告实际能填的内容对齐。
"""
import atexit
import datetime
import os
import re
import shutil
import subprocess
import tempfile
from collections import Counter

import openpyxl

from loader import Book
from schema_checks import HEADER_CANDIDATES, parse_date

NAME_RE = re.compile(r"^[①②③④⑤⑥⑦⑧⑨⑩⑪⑫]\s*([^（(]+)")
WEEK_RE = re.compile(r"\((\d{1,2})/(\d{1,2})(?:\s*[-–]\s*(\d{1,2})/(\d{1,2}))?\)")
PENDING_MARKS = ("⏳", "📅", "待体验")
COUNTED_OWNER = "本校在册"          # 用量核算仅计「本校在册」；在册人头与课时含「本校在册」及未结课「本校其他」
SOFFICE = "/Applications/LibreOffice.app/Contents/MacOS/soffice"


# ---------------------------------------------------------------- 工具
def _p(base, *parts):
    return os.path.join(base, *parts)


def _weekly_path(base, today):
    for cand in (
        _p(base, "%d月周度报告.xlsx" % today.month),
        _p(base, "周度报告.xlsx"),
        _p(base, "samples", "_周度报告", "周度报告", "%d月周度报告.xlsx" % today.month),
    ):
        if os.path.exists(cand):
            return cand
    if os.path.isdir(base):
        for fn in sorted(os.listdir(base)):
            if fn.endswith("周度报告.xlsx") and not fn.startswith("~$"):
                return _p(base, fn)
    return None


def _trio(wb):
    names = wb.sheetnames
    total = next((n for n in names if "总览" in n), None)
    wz = next((n for n in names if "华东分部" in n), None)
    z24 = next((n for n in names if "华南分部" in n), None)
    return (total, wz, z24) if (total and wz and z24) else None


def _weeks(ws):
    """从表头第 5 行解析周区间（C..G）。"""
    year = datetime.date.today().year
    out = []
    for ci in range(3, 8):
        txt = str(ws.cell(5, ci).value or "").replace("\n", " ")
        m = WEEK_RE.search(txt)
        if not m:
            continue
        m1, d1 = int(m.group(1)), int(m.group(2))
        m2, d2 = (int(m.group(3)), int(m.group(4))) if m.group(3) else (m1, d1)
        start = datetime.date(year, m1, d1)
        end = datetime.date(year, m2, d2)
        if end < start:
            end = datetime.date(year + 1, m2, d2)
        out.append(dict(col=ci, start=start, end=end,
                        label="%02d/%02d-%02d/%02d" % (m1, d1, m2, d2)))
    return out


def _row(ws, needle, max_row=32):
    for r in range(1, max_row + 1):
        if needle in str(ws.cell(r, 2).value or ""):
            return r
    return None


def _num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def _is_pending(v):
    s = str(v or "").strip()
    return any(k in s for k in PENDING_MARKS)


def _is_success(v):
    return str(v or "").strip().startswith("✅")


def _is_regular_delivery_row(ws, row_idx):
    a_txt = str(ws.cell(row_idx, 1).value or "")
    b_txt = str(ws.cell(row_idx, 2).value or "")
    if "模块三C" in a_txt or "阶段复盘" in a_txt or "阶段复盘" in b_txt:
        return False
    return True


def _member_rows(ws):
    """模块三/三C里的成员行：返回 [(姓名, 行号, 是否阶段复盘行)]，避免常规行与阶段复盘行同姓名互相覆盖。"""
    out = []
    max_r = min(ws.max_row, 45)
    for r in range(16, max_r + 1):
        a = str(ws.cell(r, 1).value or "")
        if "模块四" in a:
            break
        b = str(ws.cell(r, 2).value or "")
        m = NAME_RE.match(b)
        if m:
            out.append((m.group(1).strip(), r, not _is_regular_delivery_row(ws, r)))
    return out


def _cache_empty(path) -> bool:
    """抽查前 200 行，判断公式缓存是否成片为空。"""
    try:
        wf = openpyxl.load_workbook(path, data_only=False, read_only=True)
        wv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception:
        return False
    try:
        for name in wf.sheetnames:
            sf, sv = wf[name], wv[name]
            checked = miss = 0
            for rf, rv in zip(sf.iter_rows(max_row=200), sv.iter_rows(max_row=200)):
                for cf, cv in zip(rf, rv):
                    v = cf.value
                    if v is None:
                        continue
                    is_f = isinstance(v, str) and v.startswith("=")
                    if not is_f and type(v).__name__ in ("ArrayFormula", "DataTableFormula"):
                        is_f = True
                    if is_f:
                        checked += 1
                        if cv.value is None:
                            miss += 1
                if checked >= 40:
                    break
            if checked >= 5 and miss >= checked * 0.5:
                return True
        return False
    finally:
        wf.close(); wv.close()


_TEMP_CROSS_DIRS = []


@atexit.register
def _cleanup_cross_dirs():
    for d in _TEMP_CROSS_DIRS:
        shutil.rmtree(d, ignore_errors=True)


def _recalc(path):
    """用 LibreOffice 无头重算一份临时副本，原件不动。

    周度报告的场次/用量核算大多是公式，openpyxl 保存后缓存为空，直读会得到 0；
    这里按需重算，避免把「读不到」判成「周度报告是 0」。
    """
    if not os.path.exists(SOFFICE):
        return None
    tmp = tempfile.mkdtemp(prefix="wb_cross_")
    _TEMP_CROSS_DIRS.append(tmp)
    src = os.path.join(tmp, os.path.basename(path))
    shutil.copy2(path, src)
    out = os.path.join(tmp, "out")
    try:
        subprocess.run([SOFFICE, "--headless", "--calc", "--convert-to", "xlsx",
                        "--outdir", out, src], capture_output=True, timeout=180)
    except Exception:
        return None
    res = os.path.join(out, os.path.basename(path))
    return res if os.path.exists(res) else None


def _mom_weeks(chk, series):
    """周环比：只在上一周样本足够时判，小样本不判（避免 2→1 就报警）。"""
    for (w1, n1, h1), (w2, n2, h2) in zip(series, series[1:]):
        if n1 >= 3 and n2 <= n1 * 0.5:
            chk.add("WARN", "AIOPS-210", "环比·体验·%s→%s" % (w1["label"], w2["label"]),
                    "体验 %d → %d 场（%+.0f%%）" % (n1, n2, (n2 - n1) / n1 * 100),
                    "上周≥3 才判；确认是排期空档还是邀约失速")
        if h1 >= 10 and h2 <= h1 * 0.5:
            chk.add("WARN", "AIOPS-210", "环比·课时·%s→%s" % (w1["label"], w2["label"]),
                    "课时 %g → %g h（%+.0f%%）" % (h1, h2, (h2 - h1) / h1 * 100),
                    "上周≥10h 才判；确认是否节假日或排期断档")


def _mom_months(chk, done_months, by_exp, by_h):
    """月环比：只比已结束的月份，阈值比周环比进阶档档。"""
    if len(done_months) < 2:
        return
    m1, m2 = done_months[-2], done_months[-1]
    e1, e2 = by_exp.get(m1, 0), by_exp.get(m2, 0)
    h1m, h2m = by_h.get(m1, 0), by_h.get(m2, 0)
    if e1 >= 10 and e2 <= e1 * 0.5:
        chk.add("WARN", "AIOPS-211", "环比·月度体验·%s→%s" % ("%d-%02d" % m1, "%d-%02d" % m2),
                "体验 %d → %d 场（%+.0f%%）" % (e1, e2, (e2 - e1) / e1 * 100), "上月≥10 才判")
    if h1m >= 40 and h2m <= h1m * 0.5:
        chk.add("WARN", "AIOPS-211", "环比·月度课时·%s→%s" % ("%d-%02d" % m1, "%d-%02d" % m2),
                "课时 %g → %g h（%+.0f%%）" % (h1m, h2m, (h2m - h1m) / h1m * 100), "上月≥40h 才判")


# ---------------------------------------------------------------- 主入口
def run_cross(chk, base, files: dict | None = None):
    today = datetime.date.today()
    zb_path = _weekly_path(base, today)
    if not zb_path:
        chk.skip("AIOPS-200", "三方勾稽", "当月周度报告不存在（%d 月）" % today.month)
        return

    wb = openpyxl.load_workbook(zb_path, data_only=True)
    trio = _trio(wb)
    if not trio:
        chk.skip("AIOPS-200", "三方勾稽", "周度报告为旧结构（分分部宽表），批次 5 暂不覆盖")
        return

    # 场次/用量核算是公式，缓存为空时先重算，否则会把「读不到」当成「周度报告填了 0」
    probe_t, probe_w, _ = trio
    probe_row = _row(wb[probe_t], "当周已完课体验人数")
    if probe_row and wb[probe_t].cell(probe_row, 3).value in (None, ""):
        alt = _recalc(zb_path)
        if alt:
            wb = openpyxl.load_workbook(alt, data_only=True)
        else:
            chk.add("WARN", "AIOPS-200", "周度报告·缓存",
                    "周度报告公式缓存为空且无法重算，勾稽结果不可信", "用 WPS 打开周度报告重算后重跑")

    # AIOPS-011: 周度报告全页公式错误值扫描
    _err_tokens = {"#REF!", "#NAME?", "#VALUE!", "#N/A", "#DIV/0!", "#NUM!", "#NULL!"}
    for sh_name in wb.sheetnames:
        ws_chk = wb[sh_name]
        for r_idx in range(1, min(ws_chk.max_row, 200) + 1):
            for c_idx in range(1, min(ws_chk.max_column, 30) + 1):
                cell = ws_chk.cell(r_idx, c_idx)
                val = cell.value
                if getattr(cell, "data_type", None) == "e" or (
                    isinstance(val, str) and val.strip() in _err_tokens
                ):
                    chk.add("ERROR", "AIOPS-011",
                            "周度报告::%s::R%dC%d" % (sh_name, r_idx, c_idx),
                            "单元格存在公式错误值「%s」" % val, "检查公式引用是否越界或除零")

    t_name, wz_name, z24_name = trio
    ws_t, ws_wz, ws_24 = wb[t_name], wb[wz_name], wb[z24_name]

    weeks = _weeks(ws_t)
    if not weeks:
        chk.skip("AIOPS-200", "三方勾稽", "周度报告表头解析不出周区间（格式可能变了）")
        return
    # 常规只查已结束的周（防周一误报「体验断档」）。
    # 例外：周日（weekday()==6）当天把本周末也纳入——用户固定在周日出报，
    # 此时本周课程基本已上完，需要当场勾稽（2026-11-29 定）。
    _sunday = (today.weekday() == 6)
    done = [w for w in weeks if w["end"] < today or (_sunday and w["end"] == today)]
    if not done:
        chk.skip("AIOPS-200", "三方勾稽", "本月尚无已结束的周")
        return

    exp_path = (files or {}).get("02") or _p(base, "samples", "体验测评记录表.xlsx")
    # 体验表判定列是公式，openpyxl 保存后缓存为空 → 全部读成 0 场，先重算
    if _cache_empty(exp_path):
        alt = _recalc(exp_path)
        if alt:
            exp_path = alt
        else:
            chk.add("WARN", "AIOPS-200", "体验表·缓存",
                    "体验表公式缓存为空且无法重算，体验场次勾稽不可信",
                    "用 WPS 打开体验表重算后重跑")
    stu_path = (files or {}).get("01") or _p(base, "samples", "成员实训台账.xlsx")
    exp_book = Book(exp_path)
    stu_book = Book(stu_path)
    exp = exp_book.sheet(
        "体验与跟单中枢", candidates=HEADER_CANDIDATES["体验与跟单中枢"])
    flow = stu_book.sheet(
        "排期与用量流水", candidates=HEADER_CANDIDATES["排期与用量流水"])
    if exp is None or flow is None:
        chk.skip("AIOPS-200", "三方勾稽", "体验表或流水表读不到，勾稽无法执行")
        return

    # ---------- AIOPS-200 体验：逐周逐分部 ----------
    def exp_stat(campus, w):
        n = s = 0
        for r in exp.rows:
            if str(r.get("生源归属") or "").strip() == "外校支援":
                continue
            d = parse_date(r.get("体验日期"))
            if not d or not (w["start"] <= d <= w["end"]):
                continue
            rc = str(r.get("分部") or "").strip()
            if campus:
                if rc != campus:
                    continue
            elif rc not in ("华东分部", "华南分部"):
                continue
            if _is_pending(r.get("SOP体验成功")):
                continue
            n += 1
            if _is_success(r.get("SOP体验成功")):
                s += 1
        return n, s

    pairs = [
        ("全校", ws_t, "当周已完课体验人数", "当周体验成功人数", None),
        ("华东分部", ws_wz, "合计 · 已完课体验", "合计 · 体验成功数", "华东分部"),
        ("华南分部", ws_24, "合计 · 已完课体验", "合计 · 体验成功数", "华南分部"),
    ]
    for campus_label, ws, done_key, ok_key, campus in pairs:
        r_done, r_ok = _row(ws, done_key), _row(ws, ok_key)
        if not r_done or not r_ok:
            chk.add("WARN", "AIOPS-200", "%s·行定位" % campus_label,
                    "周度报告里找不到「已完课体验/体验成功」行", "行标签可能被改过")
            continue
        for w in done:
            n, s = exp_stat(campus, w)
            got_done = _num(ws.cell(r_done, w["col"]).value)
            got_ok = _num(ws.cell(r_ok, w["col"]).value)
            if abs(got_done - n) > 1e-6:
                chk.add("ERROR", "AIOPS-200",
                        "周度报告·%s·%s·已完课体验" % (campus_label, w["label"]),
                        "周度报告 %g 场 ≠ 体验表 %d 场（差 %+g）" % (got_done, n, got_done - n),
                        "按体验日期归周重算；核对是否遗留了已删除成员")
            if abs(got_ok - s) > 1e-6:
                chk.add("ERROR", "AIOPS-200",
                        "周度报告·%s·%s·体验成功" % (campus_label, w["label"]),
                        "周度报告 %g 场 ≠ 体验表 %d 场（差 %+g）" % (got_ok, s, got_ok - s),
                        "成功取表内机器判（✅）")

    # 上访数单独一条 WARN：表内无到场字段，爽约无法验证
    r_visit = _row(ws_t, "当周预约上访总数")
    if r_visit:
        for w in done:
            n, _ = exp_stat(None, w)
            got = _num(ws_t.cell(r_visit, w["col"]).value)
            if abs(got - n) > 1e-6:
                chk.add("WARN", "AIOPS-200", "周度报告·全校·%s·预约上访" % w["label"],
                        "周度报告 %g 场 ≠ 体验表已到访 %d 场" % (got, n),
                        "若确有爽约，此差额属正常；无到场字段，只提示不阻断")

    # ---------- AIOPS-201 课时：逐生逐周 + 分部汇总 ----------
    # 全部成员均已纳入《成员交付台账》（已无《历史遗留成员台账》），仅以中枢为唯一在册名单来源；
    # 含「本校在册」及未结课「本校其他」（如示例人员07、示例人员49），排除「外校」及「已结课·阶段复盘」。
    enrolled = set()
    member_owner = {}
    sd = stu_book.sheet("成员交付台账", candidates=HEADER_CANDIDATES["成员交付台账"])
    if sd is not None:
        for r in sd.rows:
            nm = str(r.get("成员姓名") or "").strip()
            if not nm:
                continue
            enrolled.add(nm)
            cat = str(r.get("成员分类") or "").strip()
            if cat:
                member_owner[nm] = cat

    def hours_of(name, w, retrain_only=None):
        if name not in enrolled:
            return 0.0
        tot = 0.0
        for r in flow.rows:
            if str(r.get("成员姓名") or "").strip() != name:
                continue
            d = parse_date(r.get("日期"))
            if not d or d >= today or not (w["start"] <= d <= w["end"]):
                continue
            is_ret = "阶段复盘" in str(r.get("课程类型") or "")
            if retrain_only is True and not is_ret:
                continue
            if retrain_only is False and is_ret:
                continue
            tot += _num(r.get("时长h"))
        return round(tot, 2)

    for campus_label, ws in (("华东分部", ws_wz), ("华南分部", ws_24)):
        stu_rows = _member_rows(ws)
        for name, r, is_retrain in stu_rows:
            for w in done:
                got = _num(ws.cell(r, w["col"]).value)
                want = hours_of(name, w, retrain_only=is_retrain)
                if abs(got - want) > 0.011:
                    row_tag = "阶段复盘" if is_retrain else "常规"
                    chk.add("ERROR", "AIOPS-201",
                            "周度报告·%s·%s(%s)·%s" % (campus_label, name, row_tag, w["label"]),
                            "周度报告 %g h ≠ 流水 %g h（差 %+g）" % (got, want, got - want),
                            "仅计《成员交付台账》在册成员、日期早于今天的对应类型课时")
        r_sum_h = _row(ws, "当周排期总时长")
        r_sum_n = _row(ws, "当周排期去重成员数")
        for w in done:
            want_h = round(sum(
                _num(ws.cell(r, w["col"]).value)
                for _, r, is_retrain in stu_rows
                if not is_retrain
            ), 2)
            want_n = sum(
                1
                for _, r, is_retrain in stu_rows
                if not is_retrain and _num(ws.cell(r, w["col"]).value) > 0
            )
            if r_sum_h and ws.cell(r_sum_h, w["col"]).value not in (None, ""):
                got_h = _num(ws.cell(r_sum_h, w["col"]).value)
                if abs(got_h - want_h) > 0.011:
                    chk.add("ERROR", "AIOPS-201",
                            "周度报告·%s·%s·汇总时长" % (campus_label, w["label"]),
                            "周度报告汇总 %g h ≠ 在册明细合计 %g h" % (got_h, want_h),
                            "未结课「本校在册 + 本校其他」均应计入分部排期总时长（不含已结课阶段复盘）")
            if r_sum_n and ws.cell(r_sum_n, w["col"]).value not in (None, ""):
                got_n = _num(ws.cell(r_sum_n, w["col"]).value)
                if abs(got_n - want_n) > 1e-6:
                    chk.add("ERROR", "AIOPS-201",
                            "周度报告·%s·%s·排期人数" % (campus_label, w["label"]),
                            "周度报告去重 %g 人 ≠ 在册明细去重 %d 人" % (got_n, want_n),
                            "未结课「本校在册 + 本校其他」均应计入分部排期去重人数（不含已结课阶段复盘）")

    # ---------- AIOPS-202 用量核算：本校在册计耗 + 100% 标准工期封顶 ----------
    calc = wb["实训单价核算表"] if "实训单价核算表" in wb.sheetnames else None
    if calc:
        price = {}
        cap_hours = {}
        for r in range(5, calc.max_row + 1):
            n = calc.cell(r, 3).value
            if n:
                nm = str(n).strip()
                price[nm] = _num(calc.cell(r, 10).value)
                cap_h = calc.cell(r, 8).value
                cap_hours[nm] = _num(cap_h) if cap_h not in (None, "") else _num(calc.cell(r, 7).value) * 8

        # 当月之前的历史累计课时（源自流水），作为标准工期 100% 封顶的月初已耗基数
        month_start = min(w["start"] for w in weeks)
        pre_hours = {}
        for r in flow.rows:
            nm = str(r.get("成员姓名") or "").strip()
            d = parse_date(r.get("日期"))
            if nm and d and d < month_start:
                pre_hours[nm] = pre_hours.get(nm, 0.0) + _num(r.get("时长h"))

        def _is_costed_row(ws, row_idx, nm):
            a_txt = str(ws.cell(row_idx, 1).value or "")
            b_txt = str(ws.cell(row_idx, 2).value or "")
            if any(tag in a_txt for tag in ("模块三B", "模块三C", "不计耗", "不计用量核算", "阶段复盘")):
                return False
            if any(tag in b_txt for tag in ("阶段复盘", "本校其他", "不计耗", "不计用量核算")):
                return False
            if nm in member_owner and member_owner[nm] != COUNTED_OWNER:
                return False
            return True

        done_cols = {w["col"] for w in done}
        for campus_label, ws in (("华东分部", ws_wz), ("华南分部", ws_24)):
            r_cost = _row(ws, "用量核算金额")
            if not r_cost:
                continue
            stu_rows = _member_rows(ws)
            cum_hours = {nm: pre_hours.get(nm, 0.0) for nm, _, _ in stu_rows}
            for w in sorted(weeks, key=lambda x: x["start"]):
                want = 0.0
                for name, r, is_retrain in stu_rows:
                    if is_retrain or not _is_costed_row(ws, r, name):
                        continue
                    w_hrs = _num(ws.cell(r, w["col"]).value)
                    cap = cap_hours.get(name, 0.0)
                    billable = min(w_hrs, max(0.0, cap - cum_hours[name])) if cap > 0 else w_hrs
                    cum_hours[name] += w_hrs
                    want += billable * price.get(name, 0.0)
                if w["col"] not in done_cols:
                    continue
                cached = ws.cell(r_cost, w["col"]).value
                if cached in (None, ""):
                    chk.add("INFO", "AIOPS-202", "周度报告·%s·%s·用量核算" % (campus_label, w["label"]),
                            "用量核算行无缓存值，跳过比对", "WPS 打开重算后此项会自动参与")
                    continue
                got = _num(cached)
                if abs(got - want) > 0.5:
                    chk.add("WARN", "AIOPS-202",
                            "周度报告·%s·%s·用量核算" % (campus_label, w["label"]),
                            "周度报告 %.2f 元 ≠ 封顶计耗×单价 %.2f 元" % (got, want),
                            "已按《成员交付台账》本校在册过滤、剔除模块三B，并按《实训单价核算表》标准工期总时100%封顶核算")

    # ---------- AIOPS-203 总览 ↔ 华东分部 + 华南分部 跨页汇总对账 ----------
    t_pairs = [
        ("华东分部新签", "华东分部", "新签总人数", None),
        ("华南分部新签", "华南分部", None, "新签总人数"),
        ("华东分部实收", "华东分部实收", "新签实收金额", None),
        ("华南分部实收", "华南分部实收", None, "新签实收金额"),
        ("华东分部用量核算", "华东分部用量核算", "用量核算金额", None),
        ("华南分部用量核算", "华南分部用量核算", None, "用量核算金额"),
        ("当周预约上访总数", "当周预约上访总数", "合计 · 预约上访数", "合计 · 预约上访数"),
        ("当周已完课体验人数", "当周已完课体验人数", "合计 · 已完课体验", "合计 · 已完课体验"),
        ("当周体验成功人数", "当周体验成功人数", "合计 · 体验成功数", "合计 · 体验成功数"),
        ("在读未结课总人数", "在读未结课总人数", "学习未结课在读总人数", "学习未结课在读总人数"),
        ("当周排期成员数", "当周排期成员数", "当周排期去重成员数", "当周排期去重成员数"),
        ("当周排期总时长", "当周排期总时长", "当周排期总时长", "当周排期总时长"),
    ]
    for label, t_key, wz_key, z24_key in t_pairs:
        rt = _row(ws_t, t_key)
        rw = _row(ws_wz, wz_key) if wz_key else None
        r2 = _row(ws_24, z24_key) if z24_key else None
        if not rt or (wz_key and not rw) or (z24_key and not r2):
            continue
        for w in weeks:
            tv = ws_t.cell(rt, w["col"]).value
            if tv in (None, ""):
                continue
            exp_val = 0.0
            if rw:
                exp_val += _num(ws_wz.cell(rw, w["col"]).value)
            if r2:
                exp_val += _num(ws_24.cell(r2, w["col"]).value)
            if abs(_num(tv) - exp_val) > 0.05:
                chk.add("ERROR", "AIOPS-203", "总览::%s::%s" % (label, w["label"]),
                        "总览 %g ≠ 分分部合计 %g（差 %+g）" % (_num(tv), exp_val, _num(tv) - exp_val),
                        "检查总览跨页公式是否错行或未随分分部插行同步")

    # ---------- AIOPS-204 当月新签人数 ↔ 体验表当月成交 ----------
    m_start = min(w["start"] for w in weeks)
    m_end = max(w["end"] for w in weeks)
    r_tot_sign = _row(ws_t, "全校新签合计")
    if r_tot_sign:
        zb_signed = sum(_num(ws_t.cell(r_tot_sign, w["col"]).value) for w in weeks)
        exp_signed = sum(
            1 for r in exp.rows
            if str(r.get("生源归属") or "").strip() != "外校支援"
            and str(r.get("是否成交") or "").strip() == "是"
            and str(r.get("分部") or "").strip() in ("华东分部", "华南分部")
            and (d := parse_date(r.get("体验日期"))) is not None
            and m_start <= d <= m_end
        )
        if abs(zb_signed - exp_signed) > 0.01:
            chk.add("WARN", "AIOPS-204", "周度报告·全校·当月累计新签",
                    "周度报告累计新签 %g 人 ≠ 体验表当月体验且成交 %d 人" % (zb_signed, exp_signed),
                    "排查是否存在跨月成交或体验表「是否成交」漏改")

    # ---------- AIOPS-205 在读未结课人数 ↔ 成员交付台账 ----------
    if sd is not None:
        live_active = {"华东分部": 0, "华南分部": 0}
        for r in sd.rows:
            nm = str(r.get("成员姓名") or "").strip()
            cp = str(r.get("分部") or "").strip()
            if not nm or cp not in live_active:
                continue
            if str(r.get("结课确认") or "").strip() == "是":
                continue
            if str(r.get("工期状态判定") or "").strip() == "已结课":
                continue
            sd_dt = parse_date(r.get("开始上课日"))
            taught = (_num(r.get("已上新课(h)")) + _num(r.get("已上复习(h)"))) > 0
            if (sd_dt and sd_dt <= today) or taught:
                live_active[cp] += 1
        last_col = weeks[-1]["col"]
        for cp, ws in (("华东分部", ws_wz), ("华南分部", ws_24)):
            r_act = _row(ws, "学习未结课在读总人数")
            if not r_act:
                continue
            got_act = _num(ws.cell(r_act, last_col).value)
            if abs(got_act - live_active[cp]) > 0.01:
                chk.add("WARN", "AIOPS-205", "周度报告·%s·最新周在读基数" % cp,
                        "周度报告在读 %g 人 ≠ 中枢当前未结课 %d 人" % (got_act, live_active[cp]),
                        "核对最新周是否包含刚结课成员或新开课成员未同步")

    # ---------- AIOPS-044 跨三表源头闭环（课程包参数表 & 用量核算计算器 ↔ 档案/中枢） ----------
    try:
        import yaml
        from loader import resolve_rules_path
        r_path = resolve_rules_path()
        with open(r_path, encoding="utf8") as f:
            _rules = yaml.safe_load(f)
        wbooks = _rules.get("logic_assertions", {}).get("word_books", {})
    except Exception:
        wbooks = {}

    if wbooks and exp_book.has_sheet("课程包与体验参数表"):
        try:
            wb_e = openpyxl.load_workbook(exp_path, data_only=True)
            ws_ep = wb_e["课程包与体验参数表"]
            for rr in range(5, ws_ep.max_row + 1):
                code = str(ws_ep.cell(rr, 1).value or "").strip()
                if not code or code not in wbooks:
                    continue
                exp_w = wbooks[code].get("words")
                exp_p = wbooks[code].get("price")
                got_w = ws_ep.cell(rr, 2).value
                got_p = ws_ep.cell(rr, 3).value
                if exp_w and got_w is not None and abs(_num(got_w) - float(exp_w)) > 0.5:
                    chk.add("ERROR", "AIOPS-044", "课程包与体验参数表::行%d::%s单元数" % (rr, code),
                            "%s 单元数 %g ≠ rules.yaml %s" % (code, _num(got_w), exp_w),
                            "统一课程包唯一数据源，防止实操诊断卡/体验表漂移")
                if exp_p and got_p is not None and abs(_num(got_p) - float(exp_p)) > 0.5:
                    chk.add("WARN", "AIOPS-044", "课程包与体验参数表::行%d::%s原价" % (rr, code),
                            "%s 原价 %g ≠ rules.yaml %s" % (code, _num(got_p), exp_p),
                            "核对 SOP v3.0 2.1 原价表")
            wb_e.close()
        except Exception:
            pass

    if calc and sd is not None:
        arch_sd = stu_book.sheet("成员档案与成绩库", candidates=["序号", "成员姓名"])
        arch_pay = {}
        if arch_sd is not None:
            for r in arch_sd.rows:
                nm = str(r.get("成员姓名") or "").strip()
                if nm and r.get("实付金额") not in (None, ""):
                    arch_pay[nm] = _num(r.get("实付金额"))
        sd_meta = {}
        for r in sd.rows:
            nm = str(r.get("成员姓名") or "").strip()
            if nm:
                sd_meta[nm] = (str(r.get("分部") or "").strip(), str(r.get("报名课程包") or "").strip())
        calc_seen = set()
        for rr in range(5, calc.max_row + 1):
            nm = str(calc.cell(rr, 3).value or "").strip()
            if not nm:
                continue
            calc_seen.add(nm)
            c_cp = str(calc.cell(rr, 2).value or "").strip()
            c_bk = str(calc.cell(rr, 5).value or "").strip()
            c_pay = _num(calc.cell(rr, 6).value)
            if nm in sd_meta:
                s_cp, s_bk = sd_meta[nm]
                if s_cp and c_cp and s_cp != c_cp:
                    chk.add("WARN", "AIOPS-044", "实训单价核算表::%s::分部" % nm,
                            "计算器分部「%s」≠ 在读中枢「%s」" % (c_cp, s_cp), "")
                if s_bk and c_bk and s_bk != c_bk:
                    chk.add("WARN", "AIOPS-044", "实训单价核算表::%s::课程包" % nm,
                            "计算器课程包「%s」≠ 在读中枢「%s」" % (c_bk, s_bk), "")
            if nm in arch_pay and abs(c_pay - arch_pay[nm]) > 0.5:
                chk.add("WARN", "AIOPS-044", "实训单价核算表::%s::实付" % nm,
                        "计算器实付 %g ≠ 成员档案 %g" % (c_pay, arch_pay[nm]),
                        "核对实付金额唯一口径，否则单价失真")
        for nm in sorted(set(sd_meta) - calc_seen):
            chk.add("WARN", "AIOPS-044", "实训单价核算表::缺%s" % nm,
                    "在读中枢成员「%s」未出现在《实训单价核算表》中" % nm,
                    "补入计算器行以便统一单价口径")

    # ---------- AIOPS-210 / 211 环比 ----------
    names_all = set()
    for ws in (ws_wz, ws_24):
        names_all |= {nm for nm, _, _ in _member_rows(ws)}

    series = []
    for w in sorted(done, key=lambda x: x["start"]):
        n, _ = exp_stat(None, w)
        h = round(sum(hours_of(nm, w) for nm in names_all), 2)
        series.append((w, n, h))

    _mom_weeks(chk, series)

    # 月环比：只取已结束的月份（剔除外校支援，仅计华东分部/华南分部）
    def month_end(y, m):
        return datetime.date(y + (m == 12), 1 if m == 12 else m + 1, 1) - datetime.timedelta(days=1)

    by_exp, by_h = Counter(), Counter()
    for r in exp.rows:
        if str(r.get("生源归属") or "").strip() == "外校支援":
            continue
        if str(r.get("分部") or "").strip() not in ("华东分部", "华南分部"):
            continue
        d = parse_date(r.get("体验日期"))
        if d and not _is_pending(r.get("SOP体验成功")):
            by_exp[(d.year, d.month)] += 1
    for r in flow.rows:
        d = parse_date(r.get("日期"))
        if not d or d >= today:
            continue
        if str(r.get("成员姓名") or "").strip() not in enrolled:
            continue
        by_h[(d.year, d.month)] += _num(r.get("时长h"))

    done_months = sorted(k for k in set(by_exp) | set(by_h) if month_end(*k) < today)
    _mom_months(chk, done_months, by_exp, by_h)
    exp_book.close()
    stu_book.close()
