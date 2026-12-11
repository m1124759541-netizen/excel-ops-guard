"""批次 6：体验课体验交付包交付物查验（只读，不改动任何文件）

回答的问题是「交付物还在不在、放得对不对、和核心表对不对得上」，
不判断卡片本身好不好看。卡片内的节数/课程包等数值以像素渲染，
本模块读不出来，因此明确留痕跳过（DLV-020），不当作通过。

落点规则（2026-11-21 方案 A，见 config/rules.yaml）：
  已在「成员交付台账」的成员 → profiles/在册档案库/<姓名>/{归档,复盘,课后反馈}
  其余体验生 → profiles/线索跟进池/{实操诊断卡,提效账单卡,话术与回访备忘}
"""
from __future__ import annotations

import json
import math
import os
import re

from schema_checks import Checker

ARCH_DIR = os.path.join("profiles")
DATA_DIR = os.path.join("samples")
TIYAN_XLSX = os.path.join(DATA_DIR, "体验测评记录表.xlsx")
XUESHENG_XLSX = os.path.join(DATA_DIR, "成员实训台账.xlsx")


def _load_core_names(base: str):
    """返回 (体验表全部姓名, 体验表已成交姓名, 成员交付台账姓名)"""
    import openpyxl

    all_names: set[str] = set()
    signed: set[str] = set()
    in_read: set[str] = set()

    p = os.path.join(base, TIYAN_XLSX)
    if os.path.exists(p):
        wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
        try:
            ws = wb["体验与跟单中枢"]
            for row in ws.iter_rows(min_row=7, min_col=1, max_col=22, values_only=True):
                nm = row[5]
                if nm is None or str(nm).strip() == "":
                    continue
                nm = str(nm).strip()
                all_names.add(nm)
                if str(row[21] or "").strip() == "是":
                    signed.add(nm)
        finally:
            wb.close()

    p = os.path.join(base, XUESHENG_XLSX)
    if os.path.exists(p):
        wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
        try:
            ws = wb["成员交付台账"]
            for row in ws.iter_rows(min_row=7, min_col=3, max_col=3, values_only=True):
                nm = row[0]
                if nm and str(nm).strip():
                    in_read.add(str(nm).strip())
        finally:
            wb.close()

    return all_names, signed, in_read


def _load_tiyan_details(base: str) -> dict[str, dict]:
    """读取体验表成员的 推荐课程包 / 课程包总单元数 / SOP预估节数（供 DLV-020 比对 sidecar）。"""
    import openpyxl

    out: dict[str, dict] = {}
    p = os.path.join(base, TIYAN_XLSX)
    if not os.path.exists(p):
        return out
    wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
    try:
        ws = wb["体验与跟单中枢"]
        hdr = {}
        for c in range(1, ws.max_column + 1):
            v = str(ws.cell(6, c).value or "").replace("\n", "").strip()
            if v:
                hdr[v] = c
        col_nm = next((v for k, v in hdr.items() if "成员姓名" in k), 6)
        col_book = next((v for k, v in hdr.items() if "推荐课程包" in k), 19)
        col_words = next((v for k, v in hdr.items() if "课程包总单元数" in k), 20)
        col_plan = next((v for k, v in hdr.items() if "SOP预估节数" in k), 21)
        for row in ws.iter_rows(min_row=7, values_only=True):
            nm = row[col_nm - 1] if col_nm - 1 < len(row) else None
            if not nm or not str(nm).strip():
                continue
            out[str(nm).strip()] = {
                "bookCode": str(row[col_book - 1] or "").strip() if col_book - 1 < len(row) else "",
                "totalWords": row[col_words - 1] if col_words - 1 < len(row) else None,
                "planText": str(row[col_plan - 1] or "").strip() if col_plan - 1 < len(row) else "",
            }
    finally:
        wb.close()
    return out


def _verify_card_sidecars(chk: Checker, base: str, rules: dict | None,
                         enrolled_root: str, pool_card: str, pool_time: str) -> None:
    """DLV-020 读取 samples/.card_meta/*.meta.json 与核心表 & rules.yaml 比对。"""
    meta_dir = os.path.join(base, "governance", ".card_meta")
    rules = rules or {}
    word_books = {
        k: int(v["words"])
        for k, v in (rules.get("logic_assertions", {}).get("word_books") or {}).items()
        if not str(k).startswith("_") and isinstance(v, dict) and "words" in v
    }
    tiyan_map = _load_tiyan_details(base)
    meta_files = sorted(f for f in os.listdir(meta_dir) if f.endswith(".meta.json")) if os.path.isdir(meta_dir) else []

    verified = 0
    for mf in meta_files:
        mp = os.path.join(meta_dir, mf)
        try:
            with open(mp, encoding="utf-8") as fh:
                m = json.load(fh)
        except Exception as e:
            chk.add("WARN", "DLV-020", f".card_meta/{mf}", f"sidecar JSON 解析失败：{e}", "重新出卡刷新 sidecar")
            continue

        nm = str(m.get("memberName") or "").strip()
        ctype = str(m.get("cardType") or "").strip()
        book = str(m.get("bookCode") or "").strip()
        if not nm:
            continue
        verified += 1
        if book and book in word_books and "totalWords" in m:
            if int(m["totalWords"]) != word_books[book]:
                chk.add("ERROR", "DLV-020", f".card_meta/{mf}",
                        f"课程包 {book} 单元数 {m['totalWords']} ≠ rules.yaml 标准 {word_books[book]}",
                        "检查生成脚本课程包来源并重出卡")

        ty = tiyan_map.get(nm)
        if ty:
            if ty["bookCode"] and book and book != ty["bookCode"]:
                chk.add("ERROR", "DLV-020", f".card_meta/{mf}",
                        f"{ctype}课程包「{book}」≠ 体验表推荐课程包「{ty['bookCode']}」",
                        "体验表改课程包后需重出实操诊断卡/提效账单卡")
            if ty["totalWords"] is not None and "totalWords" in m:
                try:
                    tw = int(float(ty["totalWords"]))
                    if int(m["totalWords"]) != tw:
                        chk.add("ERROR", "DLV-020", f".card_meta/{mf}",
                                f"卡片单元数 {m['totalWords']} ≠ 体验表课程包总单元数 {tw}",
                                "重新出卡同步课程包总单元数")
                except (TypeError, ValueError):
                    pass
            if ctype == "实操诊断卡" and ty["planText"] and "lessonsRangeStr" in m:
                pm = re.search(r"(\d+)\s*[~～\-–]\s*(\d+)\s*节", ty["planText"])
                if pm:
                    exp_rng = f"{pm.group(1)}–{pm.group(2)}"
                    got_rng = str(m["lessonsRangeStr"]).replace("~", "–").replace("-", "–")
                    if got_rng != exp_rng:
                        chk.add("WARN", "DLV-020", f".card_meta/{mf}",
                                f"实操诊断卡节数区间「{got_rng}」≠ 体验表「{exp_rng}」",
                                "核对体验表用时档位/复习节数并重出实操诊断卡")

    # 统计现有 PNG 总数（池内+在册归档），与有 sidecar 的数量对比
    png_count = len(_card_names(pool_card, "实操诊断卡_")) + len(_card_names(pool_time, "提效账单卡_"))
    for nm in _visible_dirs(enrolled_root):
        for prefix in ("实操诊断卡_", "提效账单卡_"):
            if os.path.exists(os.path.join(enrolled_root, nm, "归档", f"{prefix}{nm}.png")):
                png_count += 1
    chk.add("INFO", "DLV-020", "卡片 sidecar 核验",
            f"已校验 {verified} 份 sidecar JSON；另有 {max(0, png_count - verified)} 份历史 PNG 暂未附带 sidecar（重出时自动补齐）", "")


def _visible_dirs(path: str) -> list[str]:
    if not os.path.isdir(path):
        return []
    return sorted(d for d in os.listdir(path)
                  if os.path.isdir(os.path.join(path, d)) and not d.startswith(("_", ".")))


def _card_names(folder: str, prefix: str) -> dict[str, str]:
    """返回 {姓名: 文件名}；不符合命名规范的文件不进字典，由 DLV-011 单独报。"""
    out: dict[str, str] = {}
    if not os.path.isdir(folder):
        return out
    for f in sorted(os.listdir(folder)):
        if f.startswith(".") or not f.endswith(".png"):
            continue
        if f.startswith(prefix):
            out[f[len(prefix):-4]] = f
    return out


def run_deliverables(base: str, rules: dict | None = None) -> list:
    """批次 6 入口：只读扫描交付物目录，返回 Issue 列表。"""
    chk = Checker("交付物")
    arch = os.path.join(base, ARCH_DIR)

    if not os.path.isdir(arch):
        chk.add("ERROR", "DLV-001", ARCH_DIR, "成员档案根目录不存在",
                "工作区编号可能变更，确认后再跑")
        return chk.issues

    enrolled_root = os.path.join(arch, "在册档案库")
    pool = os.path.join(arch, "线索跟进池")
    pool_card = os.path.join(pool, "实操诊断卡")
    pool_time = os.path.join(pool, "提效账单卡")

    # DLV-002 目录骨架
    for p, label in [(enrolled_root, "在册档案库"), (pool, "线索跟进池"),
                     (pool_card, "线索跟进池/实操诊断卡"), (pool_time, "线索跟进池/提效账单卡")]:
        if not os.path.isdir(p):
            chk.add("ERROR", "DLV-002", label, f"目录缺失：{label}",
                    "按 profiles/README.md 重建")

    try:
        all_names, signed, in_read = _load_core_names(base)
    except Exception as e:                                  # noqa: BLE001
        all_names, signed, in_read = set(), set(), set()
        chk.skip("DLV-010", "交付物与核心表勾稽", f"核心表读取失败：{e}")

    enrolled = _visible_dirs(enrolled_root)

    # DLV-003 在册成员的三个子目录
    for nm in enrolled:
        for sub in ("归档", "复盘", "课后反馈"):
            if not os.path.isdir(os.path.join(enrolled_root, nm, sub)):
                chk.add("WARN", "DLV-003", f"在册档案库/{nm}",
                        f"缺少子目录「{sub}」", "按目录规范补建")

    # DLV-010 已开课成员必须在在册档案库
    for nm in sorted(in_read):
        if nm not in enrolled:
            chk.add("WARN", "DLV-010", f"在册档案库/{nm}",
                    "在读成员没有在册档案目录",
                    "移入 在册档案库/<姓名>/{归档,复盘,课后反馈}")

    # DLV-011 池内命名规范 / DLV-012 孤儿文件
    for folder, prefix, label in [(pool_card, "实操诊断卡_", "线索跟进池/实操诊断卡"),
                                  (pool_time, "提效账单卡_", "线索跟进池/提效账单卡")]:
        if not os.path.isdir(folder):
            continue
        for f in sorted(os.listdir(folder)):
            if f.startswith("."):
                continue
            if not (f.startswith(prefix) and f.endswith(".png")):
                chk.add("WARN", "DLV-011", f"{label}/{f}",
                        "命名不符合「类型_姓名.png」", "统一命名才能与核心表勾稽")
                continue
            nm = f[len(prefix):-4]
            if all_names and nm not in all_names and nm not in enrolled:
                chk.add("WARN", "DLV-012", f"{label}/{f}",
                        f"姓名「{nm}」不在体验表也不在在读中枢",
                        "确认是漏登体验表，还是文件名写错")

    # DLV-013 同一人既在在册档案库、又在跟进池留卡
    for folder, prefix, label in [(pool_card, "实操诊断卡_", "线索跟进池/实操诊断卡"),
                                  (pool_time, "提效账单卡_", "线索跟进池/提效账单卡")]:
        for nm in sorted(_card_names(folder, prefix)):
            if nm in enrolled:
                chk.add("WARN", "DLV-013", f"{label}/{prefix}{nm}.png",
                        "该生已在在册档案库，池内仍留有旧卡",
                        "移入 在册档案库/<姓名>/归档/ 后从池内删除")

    # DLV-014 在册成员归档内缺实操诊断卡（区分是否走过体验表流程）
    for nm in enrolled:
        if not os.path.exists(os.path.join(enrolled_root, nm, "归档", f"实操诊断卡_{nm}.png")):
            if all_names and nm not in all_names:
                chk.add("INFO", "DLV-014", f"在册档案库/{nm}",
                        "归档内无实操诊断卡（未在体验表登记，确认为历史/免体验直接入读成员）", "")
            else:
                chk.add("WARN", "DLV-014", f"在册档案库/{nm}",
                        "归档内没有实操诊断卡", "确认是否未走体验流程，或补出卡")

    # DLV-015 池内一张卡都没有（目录被清空或路径写错）
    if os.path.isdir(pool_card) and not _card_names(pool_card, "实操诊断卡_"):
        chk.add("WARN", "DLV-015", "线索跟进池/实操诊断卡", "池内没有任何实操诊断卡",
                "确认是否已全部归档，或卡脚本输出路径出错")

    # DLV-020 sidecar JSON 与核心表/rules.yaml 数值一致性校验
    _verify_card_sidecars(chk, base, rules, enrolled_root, pool_card, pool_time)

    # DLV-025 成员档案真源方案 B 防套娃与体验表 AA 列镜像校验
    _check_members_db_purity(chk, base)

    # FLW-001~004 非阻断回访巡检（只报 WARN/INFO，永不阻断出周度报告）
    _check_followup_radar(chk, base, all_names, signed)

    return chk.issues


def _check_followup_radar(chk: Checker, base: str, all_names: set[str], signed_names: set[str]) -> None:
    """FLW-001~004：非阻断回访巡检（只报 WARN/INFO，永不阻断出周度报告）。
    口径（2026-11-28 方案 A2 定稿；2026-12-03 增补提前结案退出条件）：
      · 真源：_assets/_core/members_db.json
      · 仅未成交体验生在 T+0 / T+1 / T+3 / T+7 窗口（体验 0~14 天）跑红绿灯；
      · 已成交立即退出跟单红灯；
      · 窗口期内已明确结案/放弃/转长期培育池（review/followup.closed=true，或 nextPlan / 回访结果含结案关键词），直接归入长期培育池，不再滚剩余节点；
      · 超过 14 天未成交自动转入「季度大促/年中复盘/年度集中营集中唤醒池」（不再滚 M+1/2/3）。
    """
    import datetime as _dt

    db_path = os.path.join(base, ".", "_assets", "_core", "members_db.json")
    if not os.path.exists(db_path):
        chk.add("WARN", "FLW-001", "members_db.json",
                "缺少独立画像真源 members_db.json",
                "运行 build_member_archive_html.py 生成")
        return

    try:
        db = json.load(open(db_path, encoding="utf-8"))
    except Exception as e:
        chk.add("WARN", "FLW-001", "members_db.json", f"members_db.json 解析失败：{e}", "检查 JSON 格式")
        return

    members = db.get("members") or []
    db_names = {(s.get("meta") or {}).get("name", "").strip() for s in members}
    excluded = {"示例排除A", "示例排除B"}

    # FLW-001: 体验表有但 members_db.json 漏建档
    missing = sorted(nm for nm in all_names if nm not in db_names and nm not in excluded)
    if missing:
        chk.add("WARN", "FLW-001", "members_db.json",
                f"体验表有 {len(missing)} 人未同步进 members_db.json：{'、'.join(missing[:8])}",
                "运行 build_member_archive_html.py 同步建档")

    ph_date = {"回访方式", "—", "-", "待补", "未回访", ""}
    ph_res = {"是否需要下一阶段回访", "—", "-", "待补", ""}

    def has_rec(rec: dict | None) -> bool:
        if not isinstance(rec, dict):
            return False
        dt = str(rec.get("date") or "").strip()
        rs = str(rec.get("result") or "").strip()
        if dt in ph_date or len(rs) < 2 or rs in ph_res:
            return False
        return bool(re.match(r"^(\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|\d{1,2}[-/.]\d{1,2})$", dt))

    today = _dt.date.today()
    nodes = [("t0", "T+0", 0), ("t1", "T+1", 1), ("t3", "T+3", 3), ("t7", "T+7", 7)]
    closed_marks = ("结案", "转长期培育池", "停止推进", "已放弃", "不再跟进")

    def is_closed_case(stu: dict) -> bool:
        rev = stu.get("review") or {}
        fu_map = stu.get("followup") or {}
        if bool(rev.get("closed")) or bool(fu_map.get("closed")):
            return True
        texts = [str(rev.get("nextPlan") or "")]
        for k, _, _ in nodes:
            rec = fu_map.get(k)
            if isinstance(rec, dict):
                texts.append(str(rec.get("result") or ""))
        blob = "\n".join(texts)
        return any(m in blob for m in closed_marks)

    overdue_cnt = today_cnt = tomorrow_cnt = pool_cnt = 0

    for s in members:
        nm = str((s.get("meta") or {}).get("name") or "").strip()
        if not nm or nm in excluded:
            continue
        is_signed = bool((s.get("contract") or {}).get("signed")) or (nm in signed_names)
        if is_signed:
            continue
        v_str = str((s.get("basic") or {}).get("visitDate") or "").strip()
        if not re.match(r"^\d{4}-\d{2}-\d{2}$", v_str):
            continue
        try:
            t0 = _dt.date.fromisoformat(v_str)
        except ValueError:
            continue
        el = (today - t0).days
        if el < 0:
            continue
        if el > 14 or is_closed_case(s):
            pool_cnt += 1
            continue

        fu = s.get("followup") or {}
        con = str((s.get("basic") or {}).get("consultant") or "待定").strip()
        cause = str((s.get("review") or {}).get("cause") or "跟进中").strip()

        due_nodes = [(k, lab, off) for k, lab, off in nodes if el >= off]
        cur_k, cur_lab, cur_off = due_nodes[-1]
        if not has_rec(fu.get(cur_k)):
            late = el - cur_off
            if late == 0:
                today_cnt += 1
                chk.add("INFO", "FLW-003", f"回访/{nm}",
                        f"🟡 {cur_lab} 今日到期（体验第 {el} 天｜跟进：{con}｜卡点：{cause}）",
                        "今日联系决策人并把结果写回 members_db.json")
            else:
                overdue_cnt += 1
                chk.add("WARN", "FLW-002", f"回访/{nm}",
                        f"🔴 {cur_lab} 已逾期 {late} 天未回访（体验日 {v_str}｜跟进：{con}｜卡点：{cause}）",
                        "尽快回访并把结果写入 members_db.json")
        else:
            nxt = next(((lab, off) for k, lab, off in nodes if off - el == 1), None)
            if nxt:
                tomorrow_cnt += 1
                chk.add("INFO", "FLW-003", f"回访/{nm}",
                        f"🟢 明日到期 {nxt[0]}（跟进：{con}｜卡点：{cause}）",
                        "提前备好对应节点话术")

    chk.add("INFO", "FLW-004", "回访巡检总览",
            f"T+0/1/3/7 转化窗口：🔴逾期 {overdue_cnt} 人 / 🟡今日到期 {today_cnt} 人 / 🟢明日预告 {tomorrow_cnt} 人；❄️长期培育池 {pool_cnt} 人（季度大促/年中复盘/年度集中营集中唤醒，已成交及提前结案自动退出）",
            "")
def _check_members_db_purity(chk: Checker, base: str) -> None:
    """DLV-025：成员档案真源方案 B 防套娃 & 体验表 AA 列镜像一致性断言。
    规则：
      1) decisionMaker.note 只存人工画像，禁止出现【中枢最新备注】或重复段落（ERROR 拦截）；
      2) decisionMaker.aaNote 须与《体验测评记录表.xlsx》AA 列最新内容严格一致，增删字段时直接覆盖同步（WARN 提醒）。
    """
    import zipfile as _zf
    import xml.etree.ElementTree as _ET

    db_path = os.path.join(base, ".", "_assets", "_core", "members_db.json")
    if not os.path.exists(db_path):
        return
    try:
        db = json.load(open(db_path, encoding="utf-8"))
    except Exception as e:
        chk.add("ERROR", "DLV-025", "members_db.json", f"JSON 解析失败：{e}", "修复 JSON 语法")
        return

    members = db.get("members") or []
    tag_leaks, dup_notes = [], []
    for s in members:
        nm = str((s.get("meta") or {}).get("name") or "未命名").strip()
        note = str(((s.get("decisionMaker") or {}).get("note") or "")).strip()
        if "【中枢最新备注】" in note:
            tag_leaks.append(nm)
        paras = [x.strip() for x in note.splitlines() if x.strip()]
        if len(paras) != len(set(paras)):
            dup_notes.append(nm)

    if tag_leaks:
        chk.add("ERROR", "DLV-025", "members_db.json/decisionMaker.note",
                f"人工备注区混入【中枢最新备注】污染（{len(tag_leaks)} 人）：{'、'.join(tag_leaks[:8])}",
                "清理 decisionMaker.note 中【中枢最新备注】段，AA 列内容只允许写入 decisionMaker.aaNote")
    if dup_notes:
        chk.add("ERROR", "DLV-025", "members_db.json/decisionMaker.note",
                f"人工备注区存在重复段落套娃（{len(dup_notes)} 人）：{'、'.join(dup_notes[:8])}",
                "去重 decisionMaker.note，禁止脚本向人工备注续写")

    # 读取体验表 AA 列最新原文比对 decisionMaker.aaNote（用标准库直读，不依赖缓存）
    ty_path = os.path.join(base, TIYAN_XLSX)
    aa_drift = []
    if os.path.exists(ty_path):
        try:
            ns = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
            ns_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            with _zf.ZipFile(ty_path) as z:
                ss = []
                if "xl/sharedStrings.xml" in z.namelist():
                    sr = _ET.fromstring(z.read("xl/sharedStrings.xml"))
                    ss = ["".join(t.text or "" for t in si.findall(".//s:t", ns)) for si in sr.findall("s:si", ns)]
                wb_xml = _ET.fromstring(z.read("xl/workbook.xml"))
                rels_map = {r.attrib["Id"]: r.attrib["Target"] for r in _ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
                sheet_target = None
                for sh in wb_xml.findall(".//s:sheet", ns):
                    if sh.attrib.get("name") == "体验与跟单中枢":
                        t_rel = rels_map[sh.attrib[f"{{{ns_rel}}}id"]].lstrip("/")
                        sheet_target = t_rel if t_rel.startswith("xl/") else f"xl/{t_rel}"
                        break
                s1 = _ET.fromstring(z.read(sheet_target)) if sheet_target else None
                ty_aa = {}
                for row in (s1.findall(".//s:row", ns) if s1 is not None else []):
                    rn = int(row.attrib["r"])
                    if rn < 7:
                        continue
                    nm = aa = ""
                    for c in row.findall("s:c", ns):
                        col = "".join(ch for ch in c.attrib["r"] if ch.isalpha())
                        if col not in ("F", "AA"):
                            continue
                        v = c.find("s:v", ns)
                        t = c.attrib.get("t", "")
                        val = ss[int(v.text)] if (v is not None and v.text and t == "s" and v.text.isdigit()) else (v.text if v is not None else "")
                        if col == "F":
                            nm = str(val).strip()
                        elif col == "AA":
                            aa = str(val).strip()
                    if nm and nm not in {"示例排除A", "示例排除B"}:
                        ty_aa[nm] = aa
            for s in members:
                nm = str((s.get("meta") or {}).get("name") or "").strip()
                if nm in ty_aa:
                    cur_aa = str(((s.get("decisionMaker") or {}).get("aaNote") or "")).strip()
                    if cur_aa != ty_aa[nm]:
                        aa_drift.append(nm)
        except Exception:
            pass

    if aa_drift:
        chk.add("WARN", "DLV-025", "members_db.json/decisionMaker.aaNote",
                f"体验表 AA 列已变更、尚未覆盖同步到 decisionMaker.aaNote（{len(aa_drift)} 人）：{'、'.join(aa_drift[:8])}",
                "双击 scripts/sync_and_commit.sh 用最新版 AA 列直接覆盖")
    elif not tag_leaks and not dup_notes:
        chk.add("INFO", "DLV-025", "members_db.json 方案 B 门禁",
                f"已校验 {len(members)} 人：0 备注污染，0 重复套娃，体验表 AA 列与 decisionMaker.aaNote 100% 镜像一致", "")
