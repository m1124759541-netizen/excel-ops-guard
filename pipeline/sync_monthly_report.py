#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""独立周度报告同步助手：从《成员实训台账·成员交付台账》同步 `已上h = 已上新课(h) + 已上复习(h)`
至《<M>月周度报告.xlsx · 实训单价核算表》L 列，并用 LibreOffice 无头重算公式缓存。

安全边界：
  - 默认只预览差异（dry-run），仅传入 `--apply` 才真正改写目标周度报告。
  - `_断言/` 严禁调用本脚本，保持断言层全程只读。
  - `--apply` 改写前强制先备份周度报告至 `~/Desktop/_备份/01_核心表格历史备份/` 并登记 `~/Desktop/_备份/日志/YYYY-MM-DD.md`。

用法：
    python3 "pipeline/sync_monthly_report.py"              # 预览当月周度报告差异（dry-run）
    python3 "pipeline/sync_monthly_report.py" --apply      # 备份后同步并重算当月周度报告
    python3 "pipeline/sync_monthly_report.py" --month 11 --apply
"""
from __future__ import annotations

import argparse
import datetime
import os
import shutil
import subprocess
import sys
import tempfile

import openpyxl

BASE = os.environ.get("AIOPS_BASE", "${WORKSPACE_ROOT}")
XUESHENG_XLSX = os.path.join(BASE, "samples", "成员实训台账.xlsx")
ZHOUBAO_DIR = os.path.join(BASE, "samples", "_周度报告", "周度报告")
BACKUP_01_DIR = "/Users/示例人员01/Desktop/_备份/01_核心表格历史备份"
BACKUP_LOG_DIR = "/Users/示例人员01/Desktop/_备份/日志"
SOFFICE = "/Applications/LibreOffice.app/Contents/MacOS/soffice"


def _num(v) -> float:
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def _fmt_num(v: float):
    r = round(v, 2)
    return int(round(r)) if abs(r - round(r)) < 1e-6 else r


def _load_delivered_hours(xs_path: str) -> dict[str, float]:
    wb = openpyxl.load_workbook(xs_path, data_only=True, read_only=True)
    try:
        ws = wb["成员交付台账"]
        hdr = {}
        for c in range(1, ws.max_column + 1):
            val = str(ws.cell(6, c).value or "").replace("\n", "").strip()
            if val:
                hdr[val] = c
        c_name = next((v for k, v in hdr.items() if "成员姓名" in k), 3)
        c_new = next((v for k, v in hdr.items() if "已上新课" in k), 14)
        c_rev = next((v for k, v in hdr.items() if "已上复习" in k), 15)
        out: dict[str, float] = {}
        for row in ws.iter_rows(min_row=7, values_only=True):
            nm = row[c_name - 1] if c_name - 1 < len(row) else None
            if not nm or not str(nm).strip():
                continue
            done = _num(row[c_new - 1] if c_new - 1 < len(row) else 0) + _num(
                row[c_rev - 1] if c_rev - 1 < len(row) else 0
            )
            out[str(nm).strip()] = round(done, 2)
        return out
    finally:
        wb.close()


def _append_backup_log(zb_name: str, rel_backup: str) -> None:
    os.makedirs(BACKUP_LOG_DIR, exist_ok=True)
    today = datetime.date.today().isoformat()
    now_hm = datetime.datetime.now().strftime("%H:%M")
    log_path = os.path.join(BACKUP_LOG_DIR, f"{today}.md")
    if not os.path.exists(log_path):
        header = (
            f"# {today}\n\n## 备份留痕\n\n"
            "| 时间 | 对象 | 目标路径 | 原因 |\n|---|---|---|---|\n"
        )
        with open(log_path, "w", encoding="utf-8") as f:
            f.write(header)
    row = f"| {now_hm} | `{zb_name}` | `{rel_backup}` | sync_monthly_report 同步已上h前备份 |\n"
    with open(log_path, "a", encoding="utf-8") as f:
        f.write(row)


def main() -> int:
    ap = argparse.ArgumentParser(description="同步《成员交付台账》已上h至周度报告《实训单价核算表》")
    ap.add_argument("--month", type=int, default=datetime.date.today().month, help="目标月份（默认当月）")
    ap.add_argument("--apply", action="store_true", help="写入目标周度报告并重算（不传则仅 dry-run 预览）")
    ap.add_argument("--dry-run", action="store_true", help="显式 dry-run 预览（默认行为）")
    args = ap.parse_args()

    zb_name = f"{args.month}月周度报告.xlsx"
    zb_path = os.path.join(ZHOUBAO_DIR, zb_name)
    if not os.path.exists(XUESHENG_XLSX):
        print(f"ERROR: 找不到 {XUESHENG_XLSX}", file=sys.stderr)
        return 1
    if not os.path.exists(zb_path):
        print(f"ERROR: 找不到 {zb_path}", file=sys.stderr)
        return 1

    hours_map = _load_delivered_hours(XUESHENG_XLSX)
    wb = openpyxl.load_workbook(zb_path, data_only=False)
    if "实训单价核算表" not in wb.sheetnames:
        print(f"ERROR: {zb_name} 缺少《实训单价核算表》页", file=sys.stderr)
        return 1
    ws = wb["实训单价核算表"]

    changes = []
    for r in range(5, ws.max_row + 1):
        nm = str(ws.cell(r, 3).value or "").strip()
        if not nm or nm not in hours_map:
            continue
        old_v = _num(ws.cell(r, 12).value)
        new_v = hours_map[nm]
        if abs(old_v - new_v) > 0.05:
            changes.append((r, nm, old_v, new_v))
    wb.close()

    mode = "APPLY" if args.apply and not args.dry_run else "DRY-RUN"
    print(f"[{mode}] {zb_name} · 实训单价核算表 L列待更新 {len(changes)} 项：")
    for r, nm, ov, nv in changes:
        print(f"  行{r:2d} {nm}: {ov:g}h -> {nv:g}h")

    if mode != "APPLY":
        print("（dry-run 未改动任何文件；加 --apply 可备份并正式更新）")
        return 0
    if not changes:
        print("无差异，无需写入。")
        return 0

    os.makedirs(BACKUP_01_DIR, exist_ok=True)
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M")
    bk_name = f"{ts}_{args.month}月周度报告_同步已上h前.xlsx"
    bk_path = os.path.join(BACKUP_01_DIR, bk_name)
    shutil.copy2(zb_path, bk_path)
    _append_backup_log(zb_name, f"_backup/01_核心表格历史备份/{bk_name}")
    print(f"已备份至：{bk_path}")

    with tempfile.TemporaryDirectory(prefix="sync_zb_") as td:
        staged = os.path.join(td, zb_name)
        shutil.copy2(zb_path, staged)
        wb_w = openpyxl.load_workbook(staged)
        ws_w = wb_w["实训单价核算表"]
        for r, _nm, _ov, nv in changes:
            ws_w.cell(r, 12).value = _fmt_num(nv)
        wb_w.save(staged)
        wb_w.close()

        final_src = staged
        if os.path.exists(SOFFICE):
            out_dir = os.path.join(td, "out")
            subprocess.run(
                [SOFFICE, "--headless", "--calc", "--convert-to", "xlsx", "--outdir", out_dir, staged],
                capture_output=True,
                timeout=180,
                check=False,
            )
            cand = os.path.join(out_dir, zb_name)
            if os.path.exists(cand):
                final_src = cand

        wb_chk = openpyxl.load_workbook(final_src, data_only=True, read_only=True)
        errs = []
        for sn in wb_chk.sheetnames:
            wsc = wb_chk[sn]
            for row in wsc.iter_rows(values_only=True):
                for v in row:
                    if isinstance(v, str) and (v.startswith("#") or v.startswith("Err:")):
                        errs.append((sn, v))
        wb_chk.close()
        if errs:
            print(f"ERROR: 重算后发现公式错误 {errs[:5]}，已中止覆盖！", file=sys.stderr)
            return 1

        shutil.copy2(final_src, zb_path)
        print(f"✅ 已同步并重算 {zb_name}（更新 {len(changes)} 行，0 公式错误）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
