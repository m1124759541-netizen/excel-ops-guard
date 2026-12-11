#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""数据断言入口（批次 1 结构断言 + 可选批次 3 口径断言）

用法：
    python3 run_checks.py                    # 现用三表 + 全部历史周度报告包（批次 1）
    python3 run_checks.py --logic            # 追加批次 3 口径重算（观察期内手动跑）
    python3 run_checks.py --logic --cross    # 追加批次 5 三方勾稽 + 环比异动
    python3 run_checks.py --target live      # 只查现用三表
    python3 run_checks.py --pack 2026-11-09  # 只查某一期
    python3 run_checks.py --no-report        # 只打印，不写报告文件

退出码：0 = 无 ERROR；1 = 有 ERROR（出周度报告前应阻断）。
全程只读，不改动任何数据文件。
"""
from __future__ import annotations

import argparse
import atexit
import datetime
import json
import os
import shutil
import subprocess
import sys
import tempfile

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from loader import BASE, set_rules_path                   # noqa: E402
from schema_checks import (discover_live, discover_packs, run_target,  # noqa: E402
                           Checker, check_cf_on_file)
from logic_checks import run_logic, load_rules             # noqa: E402
from deliverable_checks import run_deliverables             # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
REPORT_DIR = os.path.join(HERE, "报告")

LEVEL_ORDER = {"ERROR": 0, "WARN": 1, "INFO": 2}
SOFFICE = "/Applications/LibreOffice.app/Contents/MacOS/soffice"


def summarize(issues):
    c = {"ERROR": 0, "WARN": 0, "INFO": 0}
    for i in issues:
        c[i.level] = c.get(i.level, 0) + 1
    return c


def render_md(results, start, logic_on=False, cross_on=False):
    now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
    total = {"ERROR": 0, "WARN": 0, "INFO": 0}
    for _, issues in results:
        s = summarize(issues)
        for k in total:
            total[k] += s[k]

    verdict = "通过" if total["ERROR"] == 0 else "未通过，有阻断项"
    lines = [
        f"# 数据断言报告 · {now}",
        "",
        f"**结论：{verdict}** · ERROR {total['ERROR']} / WARN {total['WARN']} / INFO {total['INFO']}",
        "",
        ("> 范围：批次 1 结构断言 + 批次 3 口径重算（--logic）。批次 3 只覆盖两条最常错的口径："
         "课时公式重算、体验成功率分母；口径未裁决项只留痕不判对错。全程只读，未改动任何数据文件。"
         if logic_on else
         "> 批次 1 范围：结构断言（表在不在、列全不全、值合不合法、KPI 与明细对不对得上）。"
         "口径计算与跨表勾稽需 --logic 开启（批次 3，观察期内不接入出报表流程）。"
         "全程只读，未改动任何数据文件。"),
        "",
    ]
    if cross_on:
        lines.insert(3, ("> 另含批次 5 三方勾稽与环比异动（--cross）：周度报告 ↔ 体验表 ↔ 排期流水；"
                         "只比对已结束的周期，进行中的周/月跳过。"))
    if any(lab == "交付物" for lab, _ in results):
        lines.insert(3, ("> 另含批次 6 交付物查验（--deliverables）：体验交付包齐备性、落点是否符合方案 A、"
                         "文件名与核心表姓名是否对得上。卡片内数值无法从 PNG 读取，已留痕跳过。"))
    lines += [
        "## 一、总览",
        "",
        "| 检查对象 | ERROR | WARN | INFO | 结论 |",
        "|---|---|---|---|---|",
    ]
    for label, issues in results:
        s = summarize(issues)
        mark = "通过" if s["ERROR"] == 0 else "阻断"
        lines.append(f"| {label} | {s['ERROR']} | {s['WARN']} | {s['INFO']} | {mark} |")
    lines.append(f"| **合计** | **{total['ERROR']}** | **{total['WARN']}** | **{total['INFO']}** | {verdict} |")

    for level, title in (("ERROR", "二、ERROR（必须修，否则数据不可用）"),
                         ("WARN", "三、WARN（可解释即可，需复核）"),
                         ("INFO", "四、INFO（跳过项说明）")):
        rows = [(lab, i) for lab, iss in results for i in iss if i.level == level]
        lines += ["", f"## {title}", ""]
        if not rows:
            lines.append("无。")
            continue
        lines.append("| 对象 | 位置 | 问题 | 处理建议 |")
        lines.append("|---|---|---|---|")
        for lab, i in rows:
            where = (i.where or "—").replace("|", "\\|")
            msg = i.message.replace("|", "\\|")
            hint = (i.hint or "—").replace("|", "\\|")
            lines.append(f"| {lab} | `{where}` | {msg} | {hint} |")

    lines += [
        "",
        "## 五、覆盖与未覆盖",
        "",
        "**已覆盖**：文件完整性；表头行自动定位；必需列；唯一性；必填非空；枚举；数值域；日期逻辑；"
        "外键；KPI 横幅对账；公式缓存检测与无头重算；"
        "体验/结课/用量核算单价/SOP综合交付与工期判定重算（AIOPS-047/048/049/053）；"
        "10月与当月实时流水实训教练导师酬金强校验（AIOPS-052 ERROR）；15 项业务经营健康度巡检（AIOPS-130）；"
        "周度报告↔体验表↔排期流水三方勾稽与环比异动（AIOPS-200~205/210/211/044）；"
        "体验课体验交付包交付物与 sidecar JSON 数值比对（DLV-001~020）。",
        "",
        ("**未覆盖（外部数据源或实训教练招聘漏斗）**：M-01~03/07/20/23 外部经营财务项、M-04~06 招聘培训漏斗；"
         "尚未经最新卡片脚本生成 sidecar JSON 的历史遗留卡片（DLV-020 INFO 留痕）。"
         if logic_on else
         "**未覆盖**：未开启 `--logic` 时仅跑结构断言，不包含课时公式重算、判定重算与健康度巡检。"),
        "",
        f"_生成耗时 {datetime.datetime.now() - start}_",
    ]
    return "\n".join(lines)


def _formula_cache_empty(path: str) -> bool:
    """抽查前 200 行，判断公式缓存是否成片为空（openpyxl 保存后的典型症状）。"""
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


_TEMP_RECALC_DIRS = []


@atexit.register
def _cleanup_recalc_dirs():
    for d in _TEMP_RECALC_DIRS:
        shutil.rmtree(d, ignore_errors=True)


def _recalc_copy(path: str):
    """LibreOffice 无头重算一份临时副本，原件不动。失败返回 None。"""
    if not os.path.exists(SOFFICE):
        return None
    tmp = tempfile.mkdtemp(prefix="wb_cache_")
    _TEMP_RECALC_DIRS.append(tmp)
    src = os.path.join(tmp, os.path.basename(path))
    shutil.copy2(path, src)
    out = os.path.join(tmp, "out")
    try:
        subprocess.run([SOFFICE, "--headless", "--calc", "--convert-to", "xlsx",
                        "--outdir", out, src], capture_output=True, timeout=300)
    except Exception:
        return None
    res = os.path.join(out, os.path.basename(path))
    return res if os.path.exists(res) else None


def ensure_formula_cache(files: dict) -> dict:
    """把公式缓存为空的文件替换成重算副本，避免「读不到」被判成「是 0 / 是空」。

    这是跨表勾稽与结构断言共同的前提：openpyxl 存过的表缓存必空，
    直接读会把 12 条真实无误的规则刷成 ERROR（2026-11-20 实测）。
    """
    fixed = {}
    for tag, path in files.items():
        if _formula_cache_empty(path):
            alt = _recalc_copy(path)
            if alt:
                print("   ↻ %s 公式缓存为空，已用重算副本校验（原件未动）" % os.path.basename(path))
                fixed[tag] = alt
                continue
            print("   ⚠️ %s 缓存为空且无法重算，结果可能失真" % os.path.basename(path))
        fixed[tag] = path
    return fixed


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--target", choices=["live", "packs", "all"], default="live")
    ap.add_argument("--pack", help="只查某一期，如 2026-11-09")
    ap.add_argument("--base", default=BASE)
    ap.add_argument("--data-dir", help="直接指定存放待检 .xlsx 的数据目录（优先于 --base）")
    ap.add_argument("--rules", help="指定 rules.yaml 路径（默认自动查找 config/rules.yaml）")
    ap.add_argument("--report-out", help="将 Markdown 报告输出到指定路径")
    ap.add_argument("--no-report", action="store_true")
    ap.add_argument("--json", action="store_true", help="额外输出 JSON 明细")
    ap.add_argument("--logic", action="store_true",
                    help="额外跑批次 3 口径断言（默认关闭；观察期内不接入出报表流程）")
    ap.add_argument("--cross", action="store_true",
                    help="额外跑批次 5 三方勾稽 + 环比异动（仅对现用两表）")
    ap.add_argument("--deliverables", action="store_true",
                    help="额外跑批次 6 交付物查验（体验交付包齐备性、落点、命名与核心表勾稽）")
    args = ap.parse_args()

    if args.rules:
        set_rules_path(args.rules)
    effective_base = args.data_dir or args.base
    start = datetime.datetime.now()
    targets: list[tuple[str, dict]] = []

    if args.pack:
        packs = discover_packs(effective_base)
        if args.pack not in packs:
            print(f"找不到周度报告包：{args.pack}（可选：{', '.join(packs) or '无'}）")
            return 2
        targets.append((args.pack, packs[args.pack]))
    else:
        if args.target in ("live", "all"):
            targets.append(("现用两表", discover_live(effective_base)))
        if args.target in ("packs", "all"):
            targets += list(discover_packs(effective_base).items())

    if not targets:
        print("没有可检查的对象")
        return 2

    results = []
    for label, files in targets:
        originals = dict(files)          # 记下原路径：条件格式只能查原件
        files = ensure_formula_cache(files)
        issues = run_target(label, files,
                            cross_base=effective_base if (args.cross and label == "现用两表") else None)
        # AIOPS-013：在**原文件**上查条件格式。
        # LibreOffice 重算副本（wb_cache_*）转换时会丢 dxf 填充色，查副本必假阳性。
        # 只查现用两表：历史周度报告包是归档快照，格式问题不影响当下交付。
        if label == "现用两表":
            cf_chk = Checker(label)
            for _tag, _p in originals.items():
                if os.path.exists(_p):
                    check_cf_on_file(cf_chk, _p)
            issues += cf_chk.issues
        if args.logic:
            issues += run_logic(label, files,
                                 base=effective_base if label == "现用两表" else None)
        issues.sort(key=lambda i: (LEVEL_ORDER.get(i.level, 9), i.code))
        results.append((label, issues))

    if args.deliverables:
        d_issues = run_deliverables(args.base, rules=load_rules())
        d_issues.sort(key=lambda i: (LEVEL_ORDER.get(i.level, 9), i.code))
        results.append(("交付物", d_issues))

    total = {"ERROR": 0, "WARN": 0, "INFO": 0}
    for label, issues in results:
        s = summarize(issues)
        for k in total:
            total[k] += s[k]
        print(f"  {label:14s} ERROR {s['ERROR']:>2}  WARN {s['WARN']:>2}  INFO {s['INFO']:>2}")
        for i in issues:
            if i.level == "ERROR":
                print(f"      [E] {i.code} {i.where} → {i.message}")

    print(f"\n合计：ERROR {total['ERROR']} / WARN {total['WARN']} / INFO {total['INFO']}"
          f"  ·  {len(results)} 个对象")

    md = render_md(results, start, args.logic, args.cross)
    if args.report_out:
        os.makedirs(os.path.dirname(os.path.abspath(args.report_out)), exist_ok=True)
        with open(args.report_out, "w", encoding="utf-8") as f:
            f.write(md)
        print(f"报告：{args.report_out}")
    elif not args.no_report:
        os.makedirs(REPORT_DIR, exist_ok=True)
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        path = os.path.join(REPORT_DIR, f"断言报告_{stamp}.md")
        seq = 2
        while os.path.exists(path):                       # 同一秒内连跑也不覆盖
            path = os.path.join(REPORT_DIR, f"断言报告_{stamp}_{seq}.md")
            seq += 1
        with open(path, "w", encoding="utf-8") as f:
            f.write(md)
        print(f"报告：{path}")
        reports = sorted(
            f for f in os.listdir(REPORT_DIR)
            if f.startswith("断言报告_") and f.endswith(".md")
        )
        for old in reports[:-30]:
            try:
                os.remove(os.path.join(REPORT_DIR, old))
            except OSError:
                pass
    if args.json:
        payload = [{"target": lab, "issues": [i.as_dict() for i in iss]} for lab, iss in results]
        print(json.dumps(payload, ensure_ascii=False, indent=1))

    return 0 if total["ERROR"] == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
