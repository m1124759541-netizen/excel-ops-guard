# -*- coding: utf-8 -*-
"""AI-Ops Camp · 单一事实源：路径与页签常量。

工作区 2026-12-06 重组（prod/exchange/sandbox）后的现行结构。所有脚本只从这里取路径 / 页签，
不要再在各自文件里写死；目录再变动时只改本文件一处。
"""
from pathlib import Path

ROOT = Path("${WORKSPACE_ROOT}")
DATA = ROOT / "." / "datacenter"

# 三张现行表（两张活表在 DATA 根，实训导师管理台账与实训导师结算表已并入成员实训台账；周度报告按周期归入 _周度报告/周度报告）
P_APPT = DATA / "体验测评记录表.xlsx"
P_CLASS = DATA / "成员实训台账.xlsx"
P_TA = P_CLASS  # 兼容引用：实训导师管理台账与实训导师结算表已并入成员实训台账
WEEK_DIR = DATA / "_周度报告" / "周度报告"
P_WEEK = WEEK_DIR / "12月周度报告.xlsx"

# 汇报成品 / 模板 / 包目录
MONTH_DIR = ROOT / "exchange" / "out" / "周月年报成品" / "月报"
TPL_MONTH = MONTH_DIR / "月报模板" / "知识单元主讲导师汇报模板.pptx"
OUT_MONTH = MONTH_DIR / "10月汇报" / "华东分部&华南分部10月月报.pptx"
PACK_DIR = ROOT / "exchange" / "out" / "周月年报成品" / "周度报告包"
REVIEW_DIR = DATA / "_数据分析" / "复盘会" / "2026-11-06_智能学习交付复盘会"
REVIEW_CAMPUS_DIR = REVIEW_DIR / "分部版"

# 页签名（2026-11-07 起已去掉编号前缀与 00 对比页）
S_APPT = "体验与跟单中枢"
S_APPT_BOARD = "多维统计看板"
S_APPT_INVITER = "邀约人战绩榜与跟单池"
S_APPT_PARAM = "课程包与体验参数表"

S_CLASS = "成员交付台账"
S_FLOW = "排期与用量流水"
S_CHECK = "复盘追踪"
S_CLASS_BOARD = "月度看板"
S_STUDENT = "成员档案与成绩库"
S_PARAM = "参数字典"

S_WEEK_ALL = "12月全校周度报告总览"  # 每月随周度报告文件改名，改月时同步
S_WEEK_WZ = "华东区域简报"
S_WEEK_24 = "华南区域简报"
S_WEEK_CALC = "实训单价核算表"

S_TA = "实训导师管理台账"
S_TA_FUNNEL = "实训导师管理台账"
S_TA_SALARY = "实训导师结算表"

def apply_cjk_font(pptx_path, font="微软雅黑"):
    """给 pptx 里所有文字 run 补东亚字体声明，返回补齐数量。

    python-pptx 的 run.font.name 只写 <a:latin>，而中文在 OOXML 里走 <a:ea> 通道；
    缺 ea 时中文不受控：PowerPoint/WPS 会落到主题默认字体，部分渲染器甚至整片无字形。
    生成 pptx 保存后调用一次即可。
    """
    import zipfile
    import re
    import shutil

    p = str(pptx_path)
    z = zipfile.ZipFile(p)
    data = {n: z.read(n) for n in z.namelist()}
    infos = {n: z.getinfo(n) for n in z.namelist()}
    z.close()
    n_fix = 0

    def repl(m):
        nonlocal n_fix
        body = m.group(0)
        if "<a:latin " not in body or "<a:ea " in body:
            return body
        n_fix += 1
        return body.replace("</a:rPr>",
                            f'<a:ea typeface="{font}"/><a:cs typeface="{font}"/></a:rPr>')

    for n in list(data):
        if re.match(r"ppt/slides/slide\d+\.xml$", n):
            data[n] = re.sub(r"<a:rPr[^>]*>.*?</a:rPr>", repl,
                             data[n].decode("utf-8"), flags=re.S).encode("utf-8")

    tmp = p + ".tmp"
    out = zipfile.ZipFile(tmp, "w")
    for n in infos:
        zi = zipfile.ZipInfo(n, date_time=infos[n].date_time)
        zi.compress_type = infos[n].compress_type
        zi.external_attr = infos[n].external_attr
        zi.internal_attr = infos[n].internal_attr
        zi.create_system = infos[n].create_system
        out.writestr(zi, data[n])
    out.close()
    shutil.move(tmp, p)
    return n_fix


# 排期流水 L 列「生源归属」：含「外校」的课程不计入任何汇报数据。
# 口径由用户 2026-11-08 确定：常逸航等外校支援成员的课程不算数据。
EXCLUDE_FLOW_KEYWORD = "外校"


def flow_counted(ownership):
    """判断一条排期流水是否计入汇报数据。ownership 取 L 列的缓存值（公式需 data_only=True 读）。"""
    return EXCLUDE_FLOW_KEYWORD not in str(ownership or "")


# 周度报告包核心源表（实训教练已并入成员实训台账，与当月周度报告共体验交付包）
PACK_SOURCES = [
    ("01_成员实训台账", P_CLASS),
    ("02_体验测评记录表", P_APPT),
]


def week_of(month: int):
    """按包日期所在月取周度报告。当月未建则回退上月（月初提上月月报是常态），
    返回 (路径, 提示)；提示非空时必须在输出里显式告知，避免静默打包旧数据。"""
    from datetime import date
    p = WEEK_DIR / f"{month}月周度报告.xlsx"
    if p.is_file():
        return p, None
    pm = 12 if month == 1 else month - 1
    q = WEEK_DIR / f"{pm}月周度报告.xlsx"
    if q.is_file():
        return q, f"{month}月周度报告尚未创建，改用 {pm}月周度报告（本次提交的是 {pm} 月数据）"
    raise FileNotFoundError(f"缺 {month} 月周度报告，且上月周度报告也不存在：{p}")


def check_sources(*paths: Path):
    """启动即校验，缺表立刻报清楚，不要等跑到一半才 KeyError。"""
    miss = [str(p) for p in paths if not p.is_file()]
    if miss:
        raise FileNotFoundError("缺现行表：\n  " + "\n  ".join(miss))
