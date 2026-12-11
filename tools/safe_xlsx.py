# -*- coding: utf-8 -*-
"""openpyxl 安全保存：保住条件格式的判定公式。

## 为什么需要

openpyxl 保存 xlsx 时，会把 `expression` 类型条件格式规则的 `formula`
写成空字符串。文件照常能打开、数字全对，但条件恒假 → 颜色永不触发。
表现是「表格颜色全掉了」，肉眼能看出、机器检查不出来。

2026-11-29 / 12-02 两次踩坑，均由此引起（复盘自动任务、批量改表脚本）。

## 用法

把原来的 `wb.save(path)` 换成一行：

    from safe_xlsx import save_with_cf
    save_with_cf(wb, path)

逻辑：保存前把规则拷进内存 → 正常保存（formula 被写空）→
重新加载文件、把内存里的规则重放进去、再存一次。

## 边界

- 只处理 `expression` 类型（本项目全部条件格式都是这种）
- 保留原有 sqref 范围，不擅自扩行
- dxf 差异样式（颜色）随规则一起 deepcopy，不改动
- 这是经验补丁：针对「规则 formula 被写空」这一已知场景有效，
  不是 openpyxl 的根治。保存后建议跟一次 AIOPS-013 断言兜底。
"""

from __future__ import annotations

import os
from copy import deepcopy

try:
    import openpyxl
except ImportError:
    openpyxl = None  # type: ignore


def snapshot_cf(wb) -> dict:
    """把每个 sheet 的条件格式规则（sqref + rule）拷进内存。

    返回 {sheet_name: [(sqref, rule_copy), ...]}，只含 expression 规则。
    """
    snap: dict = {}
    for sn in wb.sheetnames:
        ws = wb[sn]
        items = []
        for cf_range in ws.conditional_formatting:
            sq = str(cf_range.sqref)
            for rule in cf_range.rules:
                if getattr(rule, "type", None) != "expression":
                    continue
                items.append((sq, deepcopy(rule)))
        if items:
            snap[sn] = items
    return snap


def restore_cf(path: str, snap: dict) -> int:
    """重新加载文件，把规则重放回去并保存。返回重放的规则条数。"""
    if not snap:
        return 0
    wb = openpyxl.load_workbook(path)
    n = 0
    for sn, items in snap.items():
        if sn not in wb.sheetnames:
            continue
        ws = wb[sn]
        # 清空该 sheet 现有规则（含被写空的那些）
        try:
            ws.conditional_formatting._cf_rules.clear()
        except Exception:
            pass
        for sq, rule in items:
            ws.conditional_formatting.add(sq, rule)
            n += 1
    wb.save(path)
    return n


def save_with_cf(wb, path: str) -> int:
    """安全保存：保住条件格式判定公式。返回重放的规则条数。

    参数与 `wb.save(path)` 一致，可直接替换。
    """
    snap = snapshot_cf(wb)
    wb.save(path)
    return restore_cf(path, snap)


def verify_cf(path: str) -> list:
    """自检：返回 formula 为空的条件格式位置列表（空列表 = 健康）。

    与断言 AIOPS-013 同口径，可在每次保存后顺手调一次。
    """
    broken = []
    wb = openpyxl.load_workbook(path)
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
                    broken.append(f"{sn}::{cf_range.sqref}")
    return broken


# ---------------------------------------------------------------- CLI

_REPO_ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))))
_BACKUP_DIRS = [
    os.path.join(_REPO_ROOT, "_backup", "01_核心表格历史备份"),
    os.path.expanduser("~/Desktop/_备份/01_核心表格历史备份"),
    os.path.expanduser("~/Desktop/_备份/05_成员交付物与模板备份"),
]
_COLD_ARCHIVE_HINT = "~/Desktop/_备份/20261206_AI-Ops Camp工作区_backup冷存.tar.gz"


def _health(path: str) -> tuple:
    """返回 (规则总数, formula空数, 颜色空数)。"""
    tot = bad_f = bad_c = 0
    wb = openpyxl.load_workbook(path)
    for sn in wb.sheetnames:
        ws = wb[sn]
        if getattr(ws, "sheet_state", "visible") != "visible":
            continue
        for cf_range in ws.conditional_formatting:
            for rule in cf_range.rules:
                if getattr(rule, "type", None) != "expression":
                    continue
                tot += 1
                fml = getattr(rule, "formula", None)
                if (not fml) or all(
                    str(x).strip() in ("", '""', "''", "None", "none") for x in fml
                ):
                    bad_f += 1
                    continue
                fg = None
                if rule.dxf and rule.dxf.fill and rule.dxf.fill.fgColor:
                    fg = rule.dxf.fill.fgColor.rgb
                if (not fg) or str(fg) in ("00000000", "None"):
                    bad_c += 1
    return tot, bad_f, bad_c


def _find_best_backup(target: str) -> str | None:
    """在备份目录里找规则最完整的一份（颜色优先，其次 formula）。

    只认同名文件族：备份名形如 `YYYYMMDD_HHMM_<说明>_<原名>.xlsx`，
    以「原名」结尾即视为同一张表的历史版本。
    """
    base = os.path.basename(target)
    stem = base.rsplit(".", 1)[0]          # 去掉扩展名再匹配，备份名形如
    cands = []
    for bdir in _BACKUP_DIRS:
        if os.path.isdir(bdir):
            cands.extend(
                os.path.join(bdir, f) for f in os.listdir(bdir)
                if f.endswith(".xlsx") and (stem in f or f.endswith(base))
            )
    if not cands:
        return None
    best, best_key = None, None
    for p in sorted(cands, key=os.path.getmtime, reverse=True):
        try:
            tot, bad_f, bad_c = _health(p)
        except Exception:
            continue
        if tot == 0:
            continue
        key = (-bad_c, -bad_f, os.path.getmtime(p))   # 颜色完好优先，其次公式，再次最新
        if best_key is None or key > best_key:
            best, best_key = p, key
    return best


def _cmd_check(args) -> int:
    tot, bad_f, bad_c = _health(args.file)
    print(f"规则总数：{tot}")
    print(f"formula 为空：{bad_f}")
    print(f"填充色丢失：{bad_c}")
    if bad_f or bad_c:
        print("\n建议修复：")
        print(f'  python3 {os.path.relpath(__file__)} repair "{args.file}" --auto')
        return 1
    print("\n✅ 条件格式健康")
    return 0


def _cmd_repair(args) -> int:
    target = args.file
    if not os.path.exists(target):
        print(f"❌ 目标不存在：{target}")
        return 2
    src = args.src or (_find_best_backup(target) if args.auto else None)
    if not src:
        print(f"❌ 未找到可用备份（原 _backup/ 已冷存至 {_COLD_ARCHIVE_HINT}）；请解压后用 --src / --from 手工指定一份规则完好的备份")
        return 2
    tot_s, bad_f_s, bad_c_s = _health(src)
    print(f"备份来源：{src}")
    print(f"  规则 {tot_s} 条 / formula 空 {bad_f_s} / 颜色丢 {bad_c_s}")
    if bad_f_s or bad_c_s:
        print("⚠️ 这份备份本身也不完整，修复后可能仍有残留")
    tot_t, bad_f_t, bad_c_t = _health(target)
    print(f"目标现状：规则 {tot_t} 条 / formula 空 {bad_f_t} / 颜色丢 {bad_c_t}")
    snap = snapshot_cf(openpyxl.load_workbook(src))
    n = restore_cf(target, snap)
    tot2, bad_f2, bad_c2 = _health(target)
    print(f"\n重放 {n} 条规则后：规则 {tot2} 条 / formula 空 {bad_f2} / 颜色丢 {bad_c2}")
    ok = (bad_f2 == 0 and bad_c2 == 0)
    print("✅ 修复完成" if ok else "⚠️ 仍有残留，请人工核对")
    return 0 if ok else 1


def main(argv=None) -> int:
    import argparse
    ap = argparse.ArgumentParser(
        prog="safe_xlsx", description="条件格式自检与修复（formula + 填充色）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    c = sub.add_parser("check", help="自检一份表格")
    c.add_argument("file")
    c.set_defaults(func=_cmd_check)
    r = sub.add_parser("repair", help="从备份重建条件格式")
    r.add_argument("file")
    r.add_argument("--from", "--src", dest="src", default=None, help="手工指定备份路径（原 _backup 已冷存，建议显式传入）")
    r.add_argument("--auto", action="store_true", help="自动在冷存/备份目录挑规则最完整的备份（找不到则报错提示）")
    r.set_defaults(func=_cmd_repair)
    ns = ap.parse_args(argv)
    return ns.func(ns)


if __name__ == "__main__":
    raise SystemExit(main())
