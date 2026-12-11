#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""打包「华东分部 & 华南分部 分部周度报告包」体验交付包（核心两表 + 当月周度报告）。

现行结构（核心两表一体收口后）：
  源表  samples/{体验测评记录表,成员实训台账}.xlsx
  周度报告  samples/{月}月周度报告.xlsx
  输出  exchange/out/周月年报成品/周度报告包/<日期>/
          ├── 01_成员实训台账_<日期>.xlsx
          ├── 02_体验测评记录表_<日期>.xlsx
          ├── 04_周度报告_<日期>.xlsx
          ├── 00_文件清单.txt
          └── 华东分部&华南区域简报包_<日期>.zip   ← zip 放在日期子目录内

流程：校验三份源文件 → 体检（与上一版比 MD5）→ 用户确认 → 复制 → 清单 → 打 zip。
触发方式见工作区 skill `weekly-pack`：不做定时自动打包。

⚠ 成员实训台账（实训导师管理台账/实训导师结算表页签）含银行卡号、手机号，对外发送前须确认接收方。
"""
import argparse
import hashlib
import re
import shutil
import subprocess
import sys
import zipfile
from datetime import datetime

from aiops_sources import PACK_DIR, PACK_SOURCES, ROOT, week_of, check_sources

ZIP_NAME = "华东分部&华南区域简报包_{ds}.zip"

CHECK_DIR = ROOT / "." / "workbench" / "_断言"
CHECK_SCRIPT = CHECK_DIR / "run_checks.py"


def run_gate(skip: bool = False) -> bool:
    """批次 4 · 出包前的数据断言闸门。返回 True 才放行。

    跑 `run_checks.py --target live --logic --cross`：
      · 退出码 0 → 放行；
      · 退出码非 0 → 打印阻断项并拒绝出包，**不写任何文件**；
      · 脚本或依赖缺失 → 同样阻断（闸门失败要朝安全一侧倒）。
    WARN 不阻断：公式缓存类告警在 WPS 重算前会长期存在，属已知噪声。
    """
    if skip:
        print("⚠️  已跳过数据断言（--skip-check）：本次出包未经校验，风险自负。\n")
        return True

    if not CHECK_SCRIPT.exists():
        print("⛔️ 找不到断言脚本：%s" % CHECK_SCRIPT)
        print("   闸门失败按阻断处理。确认脚本位置后再出包。\n")
        return False

    print("── 出包前数据断言（--target live --logic --cross）" + "─" * 16)
    try:
        proc = subprocess.run(
            [sys.executable, str(CHECK_SCRIPT), "--target", "live", "--logic", "--cross"],
            cwd=str(CHECK_DIR), capture_output=True, text=True, timeout=600)
    except subprocess.TimeoutExpired:
        print("⛔️ 断言超时（>10 分钟），已阻断。\n")
        return False
    except Exception as exc:                      # 解释器缺失等
        print("⛔️ 断言无法执行：%s\n" % exc)
        return False

    out = [ln for ln in (proc.stdout or "").strip().splitlines() if ln.strip()]
    for ln in out[-8:]:
        print("   " + ln)

    if proc.returncode != 0:
        print("\n⛔️ 断言未通过，已阻断出包。")
        print("   按上面 ERROR 修完数据后重跑；确需强行出包加 --skip-check。")
        if proc.stderr:
            print("   stderr: " + proc.stderr.strip().splitlines()[-1][:160])
        print()
        return False

    print("✅ 断言通过（ERROR 0），继续打包。\n")
    return True



def md5_head(p, n=8):
    h = hashlib.md5()
    with open(p, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()[:n]


def age_text(t):
    d = datetime.now() - t
    if d.days >= 1:
        return f"{d.days} 天前"
    h = int(d.total_seconds() // 3600)
    return f"{h} 小时前" if h >= 1 else "刚刚"


def stem(fname):
    """去掉编号前缀与日期后缀，用于跨版本匹配同一份文件。"""
    s = re.sub(r"^\d\d_", "", fname)
    return re.sub(r"_\d{4}-\d{2}-\d{2}\.xlsx$", "", s)


def previous_pack(ds):
    if not PACK_DIR.is_dir():
        return None
    cands = [p for p in PACK_DIR.iterdir()
             if p.is_dir() and re.fullmatch(r"\d{4}-\d{2}-\d{2}", p.name) and p.name < ds]
    return sorted(cands, key=lambda p: p.name)[-1] if cands else None


def health_check(plan, ds):
    """按内容 MD5 对比上一版，判断这次每份源文件到底有没有变。"""
    prev = previous_pack(ds)
    rows = []
    for name, src in plan:
        old = None
        if prev:
            old = next((f for f in prev.iterdir()
                        if f.is_file() and f.suffix == ".xlsx" and stem(f.name) == stem(name)), None)
        st = src.stat()
        mtime = datetime.fromtimestamp(st.st_mtime)
        cur = md5_head(src)
        state = "新增" if old is None else ("未改动" if md5_head(old) == cur else "已更新")
        rows.append(dict(name=name, src=src, state=state,
                         mtime=mtime, age=age_text(mtime), md5=cur))
    return prev, rows


def print_health(prev, rows):
    if prev is None:
        print("── 首次打包（无上一版可对比）\n")
        return
    print(f"── 与上一版对比（{prev.name}）")
    for r in rows:
        print(f"  {r['name']:<34} {r['state']:<4} 源文件 {r['mtime']:%m-%d %H:%M}（{r['age']}）")
    stale = [r["name"] for r in rows if r["state"] == "未改动"]
    if len(stale) == len(rows):
        print("\n  ⚠️ 体验交付包与上一版完全相同，可能是重复打包旧数据。")
    elif stale:
        print(f"\n  ⚠️ 以下 {len(stale)} 份自上一版未改动，确认是否需要更新：")
        for n in stale:
            print(f"     · {n}")
    print()


def build_plan(ds, month):
    """体验交付包清单：前两份固定源表，第三份按月取周度报告。"""
    week, note = week_of(month)
    plan = [(f"{prefix}_{ds}.xlsx", src) for prefix, src in PACK_SOURCES]
    plan.append((f"04_周度报告_{ds}.xlsx", week))
    return plan, note


def validate(plan):
    srcs = [src for _, src in plan]
    check_sources(*srcs)
    missing = [(n, s) for n, s in plan if not s.is_file()]
    for n, s in missing:
        print(f"❌ 缺源文件：{n} ← {s}")
    return not missing


def main():
    ap = argparse.ArgumentParser(description="打包分部周度报告包体验交付包")
    ap.add_argument("date", help="包日期 YYYY-MM-DD")
    ap.add_argument("--dry-run", action="store_true", help="只预览与体检，不写盘")
    ap.add_argument("--rebuild", action="store_true", help="目标已存在时允许覆盖")
    ap.add_argument("--strict", action="store_true", help="有文件自上一版未改动即退出")
    ap.add_argument("--skip-check", action="store_true", help="跳过出包前数据断言（不推荐）")
    a = ap.parse_args()

    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", a.date):
        sys.exit("日期格式应为 YYYY-MM-DD")
    d = datetime.strptime(a.date, "%Y-%m-%d")
    ds = d.strftime("%Y-%m-%d")

    plan, note = build_plan(ds, d.month)
    if note:
        print(f"ℹ️  {note}")
    if not validate(plan):
        sys.exit(1)

    out_dir = PACK_DIR / ds
    zip_path = out_dir / ZIP_NAME.format(ds=ds)
    if (out_dir.exists() or zip_path.exists()) and not a.rebuild:
        print(f"⚠️ 目标已存在：{out_dir}")
        print("   如需覆盖重建，加 --rebuild")
        sys.exit(1)

    if not run_gate(a.skip_check):
        sys.exit(1)

    prev, rows = health_check(plan, ds)
    print_health(prev, rows)
    if a.strict and any(r["state"] == "未改动" for r in rows):
        sys.exit("已按 --strict 退出：有文件未更新。")

    if a.dry_run:
        print(f"将输出到：{out_dir.relative_to(ROOT)}/")
        for r in rows:
            print(f"  {r['name']:<34} ← {r['src'].relative_to(ROOT)}  "
                  f"{r['src'].stat().st_size / 1024:.0f} KB  md5 {r['md5']}")
        print(f"  {ZIP_NAME.format(ds=ds)}")
        print("[dry-run] 未写盘")
        return

    if out_dir.exists():
        shutil.rmtree(out_dir)
    out_dir.mkdir(parents=True)

    lines = [
        "AI-Ops Camp · 华东分部&华南区域简报包 · 文件清单",
        "=" * 54,
        f"生成时间：{datetime.now():%Y-%m-%d %H:%M}",
        f"包日期：{ds}",
        "文件数量：3 个",
        "",
        "文件名                         源文件最后修改        MD5(前8位)",
        "-" * 54,
    ]
    for name, src in plan:
        shutil.copy2(src, out_dir / name)
        mtime = datetime.fromtimestamp(src.stat().st_mtime).strftime("%Y-%m-%d %H:%M")
        lines.append(f"{name:<30} {mtime}  {md5_head(src)}")
    lines += [
        "-" * 54,
        "",
        "内容说明：",
        "  01 成员实训台账 —— 在读交付 / 排期实训用量流水 / 复盘 / 实训导师管理台账(含发薪卡号与招培漏斗) / 实训导师结算表 / 档案 / 看板",
        "  02 体验测评记录表 —— 体验与跟单中枢 / 多维统计看板 / 邀约人战绩榜",
        "  04 周度报告           —— 全校总览 / 华东分部 / 华南分部 / 用量核算单价计算器",
        "",
        "包内文件为生成时刻从单一事实源复制的副本，MD5 与源文件一致。",
        "如需核对，请以「samples/」内的现行表为准。",
    ]
    (out_dir / "00_文件清单.txt").write_text("\n".join(lines), encoding="utf-8")

    # zip 放在日期子目录内，且不含 zip 自身
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zo:
        for f in sorted(out_dir.iterdir()):
            if f.is_file() and f.name != zip_path.name:
                zo.write(f, f.name)

    print(f"✔ 已打包：{out_dir.relative_to(ROOT)}/")
    for f in sorted(out_dir.iterdir()):
        print(f"   {f.name}  {f.stat().st_size / 1024:.0f} KB")
    print(f"✔ zip：{zip_path.name}  {zip_path.stat().st_size / 1024:.0f} KB")


if __name__ == "__main__":
    main()
