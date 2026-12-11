#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
生成 100% 虚构的演示 Excel 样本（华东分部 / 华南分部；虚构成员林一凡、苏雨桐、周明远等）：
  - samples/clean/  : 规范无误的核心两表，断言引擎返回退出码 0 (ERROR 0)
  - samples/broken/ : 刻意埋入 5 类典型业务缺陷，断言引擎返回退出码 1 并生成诊断报告
"""

from __future__ import annotations

import datetime
import os
import openpyxl
from openpyxl.worksheet.datavalidation import DataValidation

HERE = os.path.dirname(os.path.abspath(__file__))
CLEAN_DIR = os.path.join(HERE, "clean")
BROKEN_DIR = os.path.join(HERE, "broken")

WORD_BOOKS = [
    ("A", 820, 7800, 4),
    ("A+", 600, 6300, 2),
    ("B1", 1107, 8800, 5),
    ("L2", 1195, 9300, 4),
    ("CQ", 1740, 11730, 6),
]

SPEED_TIERS = [
    ("10 分钟", 56, 224),
    ("12 分钟", 49, 196),
    ("14 分钟", 42, 168),
    ("16 分钟", 35, 140),
    ("18 分钟", 28, 112),
]


def build_course_workbook(path: str, broken: bool = False) -> None:
    wb = openpyxl.Workbook()

    # 1. 成员交付台账
    ws_read = wb.active
    ws_read.title = "成员交付台账"
    ws_read["A3"] = "在册总人数"
    ws_read["A4"] = "3 人"
    headers_read = [
        "序号", "分部", "成员姓名", "岗位档位", "学习模式", "报名课程包", "应学单元数",
        "开始上课日", "原定结课日", "体验档位", "每周计划(h)", "已学单元数", "学习进度",
        "已上新课(h)", "已上复习(h)", "预排未上(h)", "实际速度", "折合速度",
        "剩余新课(h)", "还需复习(h)", "真实预计结课", "工期状态判定",
        "学后检测率", "复习正确率", "周均复盘", "SOP综合交付诊断", "标准工期进度",
        "结课确认", "成员分类",
    ]
    for col, h in enumerate(headers_read, 1):
        ws_read.cell(6, col, value=h)

    today = datetime.date.today()
    start_d = today - datetime.timedelta(days=20)
    end_d = today + datetime.timedelta(days=30)

    members = [
        (1, "华东分部", "林一凡", "高阶档", "每日跟练", "CQ", 1740, start_d, end_d, "12 分钟", 4, 870, 0.50, 4, 0, 0, 54.4, 217, 16, 4, end_d, "✅ 正常", 0.92, 0.91, 6, "✅ 健康推进", 0.42, "", "本校在册"),
        (2, "华南分部", "苏雨桐", "进阶档", "周末集中", "L2", 1195, start_d, end_d, "14 分钟", 4, 600, 0.50, 4, 0, 0, 50.0, 200, 12, 8, end_d, "✅ 正常", 0.90, 0.89, 3, "✅ 健康推进", 0.30, "", "本校在册"),
        (3, "华东分部", "周明远", "入门档", "每日跟练", "A", 820, start_d, end_d, "10 分钟", 4, 410, 0.50, 4, 0, 0, 51.3, 205, 8, 8, end_d, "✅ 正常", 0.95, 0.93, 7, "✅ 健康推进", 0.25, "", "本校在册"),
    ]
    for idx, row in enumerate(members, 7):
        for c, val in enumerate(row, 1):
            ws_read.cell(idx, c, value=val)

    if broken:
        # 缺陷 ①: #REF! 公式错误 (AIOPS-011)
        ws_read.cell(7, 26, value="#REF!")
        # 缺陷 ②: 枚举越界 — 分部写成非法值「华北区」(AIOPS-030)
        ws_read.cell(8, 2, value="华北区")
        # 缺陷 ⑤-a: 应学单元数篡改，与 rules.yaml 标准单元数不符 (AIOPS-045)
        ws_read.cell(9, 7, value=999)

    # 2. 排期与用量流水
    ws_flow = wb.create_sheet("排期与用量流水")
    headers_flow = [
        "日期", "年月", "星期", "开始时间", "时长h", "成员姓名", "成员来源",
        "上课实训教练", "备注", "课程类型", "完课状态", "生源归属", "实训教练导师酬金",
    ]
    for col, h in enumerate(headers_flow, 1):
        ws_flow.cell(5, col, value=h)

    d1 = today - datetime.timedelta(days=5)
    d2 = today - datetime.timedelta(days=4)
    wd = "一二三四五六日"
    flows = [
        (d1, d1.strftime("%Y-%m"), f"周{wd[d1.weekday()]}", datetime.time(14, 0), 4, "林一凡", "华东分部", "陈默", "", "新课", "✅ 已完课", "本校在册", 60),
        (d2, d2.strftime("%Y-%m"), f"周{wd[d2.weekday()]}", datetime.time(14, 0), 4, "苏雨桐", "华南分部", "许晴", "", "新课", "✅ 已完课", "本校在册", 60),
        (d2, d2.strftime("%Y-%m"), f"周{wd[d2.weekday()]}", datetime.time(8, 0), 4, "周明远", "华东分部", "陈默", "", "新课", "✅ 已完课", "本校在册", 60),
    ]
    if broken:
        # 缺陷 ③: 外键孤立记录 — 排期流水出现未在参数字典登记的成员「钱多多」(AIOPS-040)
        flows.append((d2, d2.strftime("%Y-%m"), f"周{wd[d2.weekday()]}", datetime.time(16, 0), 2, "钱多多", "华东分部", "陈默", "", "新课", "✅ 已完课", "本校在册", 30))

    for idx, row in enumerate(flows, 6):
        for c, val in enumerate(row, 1):
            ws_flow.cell(idx, c, value=val)

    dv = DataValidation(type="list", formula1="=参数字典!$E$5:$E$10", allow_blank=True)
    ws_flow.add_data_validation(dv)
    dv.add("H6:H20")

    # 3. 月度看板
    ws_board = wb.create_sheet("月度看板")
    headers_board = ["序号", "分部", "成员姓名", "生源归属", "本月新课(h)", "本月复习(h)", "本月合计(h)"]
    for col, h in enumerate(headers_board, 1):
        ws_board.cell(5, col, value=h)
    for idx, (nm, camp, hrs) in enumerate([("林一凡", "华东分部", 4), ("苏雨桐", "华南分部", 4), ("周明远", "华东分部", 4)], 6):
        ws_board.cell(idx, 1, value=idx - 5)
        ws_board.cell(idx, 2, value=camp)
        ws_board.cell(idx, 3, value=nm)
        ws_board.cell(idx, 4, value="本校在册")
        ws_board.cell(idx, 5, value=hrs)
        ws_board.cell(idx, 6, value=0)
        ws_board.cell(idx, 7, value=hrs)

    # 4. 复盘追踪（表头第 6 行，B 列为成员姓名，数据第 7..9 行）
    ws_dk = wb.create_sheet("复盘追踪")
    for col, h in enumerate(["分部", "成员姓名", "岗位档位", "成员分类"], 1):
        ws_dk.cell(6, col, value=h)
    for idx, (nm, camp, grd) in enumerate([("林一凡", "华东分部", "高阶档"), ("苏雨桐", "华南分部", "进阶档"), ("周明远", "华东分部", "入门档")], 7):
        ws_dk.cell(idx, 1, value=camp)
        ws_dk.cell(idx, 2, value=nm)
        ws_dk.cell(idx, 3, value=grd)
        ws_dk.cell(idx, 4, value="本校在册")

    # 5. 成员档案与成绩库
    ws_arch = wb.create_sheet("成员档案与成绩库")
    ws_arch.cell(5, 1, value="序号")
    ws_arch.cell(5, 2, value="分部")
    ws_arch.cell(5, 3, value="成员姓名")
    for idx, (nm, camp) in enumerate([("林一凡", "华东分部"), ("苏雨桐", "华南分部"), ("周明远", "华东分部")], 6):
        ws_arch.cell(idx, 1, value=idx - 5)
        ws_arch.cell(idx, 2, value=camp)
        ws_arch.cell(idx, 3, value=nm)

    # 6. 实训导师管理台账
    ws_ta = wb.create_sheet("实训导师管理台账")
    ws_ta["A3"] = "本组累计招培总数"
    ws_ta["A4"] = "2 人"
    ws_ta["D3"] = "本组在岗可排期人力"
    ws_ta["D4"] = "2 人"
    ws_ta["G3"] = "📤 跨校调配支援人数"
    ws_ta["G4"] = "0 人"
    headers_ta = ["序号", "实训教练姓名", "状态与流向分类", "当前驻点分部", "招聘/培训导师", "手机号"]
    for col, h in enumerate(headers_ta, 1):
        ws_ta.cell(6, col, value=h)
    ws_ta.append([1, "陈默", "✅ 本组在岗主力", "华东分部", "示例人员32", "13800000001"])
    ws_ta.append([2, "许晴", "✅ 本组在岗主力", "华南分部", "示例人员32", "13800000002"])

    # 7. 实训导师结算表
    ws_gz = wb.create_sheet("实训导师结算表")
    cur_m = today.month
    ws_gz["A4"] = f"一、2026年 {cur_m} 月实训导师结算表核算实时主表"
    for col, h in enumerate(["序号", "实训教练姓名", "上课成员", "岗位档位", "课程包", f"{cur_m}月课次", "计费小时(h)", "成员导师酬金", "实训教练应发"], 1):
        ws_gz.cell(5, col, value=h)
    ws_gz.cell(6, 1, value=1); ws_gz.cell(6, 2, value="陈默"); ws_gz.cell(6, 6, value=2); ws_gz.cell(6, 7, value=8); ws_gz.cell(6, 8, value=120); ws_gz.cell(6, 9, value=120)
    ws_gz.cell(7, 1, value=2); ws_gz.cell(7, 2, value="许晴"); ws_gz.cell(7, 6, value=1); ws_gz.cell(7, 7, value=4); ws_gz.cell(7, 8, value=60); ws_gz.cell(7, 9, value=60)
    ws_gz.cell(8, 1, value="合计"); ws_gz.cell(8, 6, value=3); ws_gz.cell(8, 7, value=12); ws_gz.cell(8, 8, value=180); ws_gz.cell(8, 9, value=180)

    # 8. 参数字典
    ws_dict = wb.create_sheet("参数字典")
    dict_headers = {
        1: "排期成员名单", 2: "所属分部", 3: "成员来源字典", 5: "实训教练团队名单",
        10: "课程包代码", 11: "标准单元数", 12: "标准原价(元)",
        14: "体验档位", 15: "标准速度(单元/h)", 16: "标准速度(单元/节)", 17: "标准工期天数(天)",
    }
    for c, h in dict_headers.items():
        ws_dict.cell(4, c, value=h)
    for i, (nm, camp) in enumerate([("林一凡", "华东分部"), ("苏雨桐", "华南分部"), ("周明远", "华东分部")], 5):
        ws_dict.cell(i, 1, value=nm)
        ws_dict.cell(i, 2, value=camp)
    for i, src in enumerate(["华东分部", "华南分部"], 5):
        ws_dict.cell(i, 3, value=src)
    for i, ta in enumerate(["陈默", "许晴"], 5):
        ws_dict.cell(i, 5, value=ta)
    for i, (code, words, price, days) in enumerate(WORD_BOOKS, 5):
        ws_dict.cell(i, 10, value=code)
        ws_dict.cell(i, 11, value=words)
        ws_dict.cell(i, 12, value=price)
        ws_dict.cell(i, 17, value=days)
    for i, (tier, sp_h, sp_l) in enumerate(SPEED_TIERS, 5):
        ws_dict.cell(i, 14, value=tier)
        ws_dict.cell(i, 15, value=sp_h)
        ws_dict.cell(i, 16, value=sp_l)

    wb.save(path)


def build_trial_workbook(path: str, broken: bool = False) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "体验与跟单中枢"

    # 横幅 KPI（clean 态 100% 与明细一致；broken 态埋入横幅勾稽不等缺陷）
    ws["A3"] = "累计登记人数"; ws["A4"] = "3 人" if not broken else "9 人"
    ws["D3"] = "已到访体验数"; ws["D4"] = "3 人" if not broken else "9 人"
    ws["G3"] = "体验成功数";   ws["G4"] = "2 人"
    ws["J3"] = "体验成功率";   ws["J4"] = "66.7%"
    ws["M3"] = "成交率(成交÷成功)"; ws["M4"] = "50.0%"

    headers = [
        "序号", "分部", "体验日期", "成员姓名", "用时MIN", "踩坑数",
        "SOP体验成功", "推荐课程包", "课程包总单元数", "SOP预估节数", "是否成交", "生源归属",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(6, c, value=h)

    today = datetime.date.today()
    d = today - datetime.timedelta(days=10)
    rows = [
        (1, "华东分部", d, "林一凡", 12, 1, "✅ 是", "CQ", 1740, "11~13节 (196单元/节)", "是", "本校"),
        (2, "华南分部", d, "苏雨桐", 14, 2, "✅ 是", "L2", 1195, "10~12节 (168单元/节)", "否", "本校"),
        # broken 态缺陷 ④: 二维判定用时 17 分且踩坑 4 个应为 ❌ 否，却错误标成 ✅ 是 (AIOPS-047)
        (3, "华东分部", d, "沈知行", 17, 4, "✅ 是" if broken else "❌ 否", "A", 820, "10~12节 (112单元/节)", "否", "本校"),
    ]
    for idx, row in enumerate(rows, 7):
        for c, val in enumerate(row, 1):
            ws.cell(idx, c, value=val)

    wb.save(path)


def main() -> None:
    os.makedirs(CLEAN_DIR, exist_ok=True)
    os.makedirs(BROKEN_DIR, exist_ok=True)

    build_course_workbook(os.path.join(CLEAN_DIR, "成员实训台账.xlsx"), broken=False)
    build_trial_workbook(os.path.join(CLEAN_DIR, "体验测评记录表.xlsx"), broken=False)

    build_course_workbook(os.path.join(BROKEN_DIR, "成员实训台账.xlsx"), broken=True)
    build_trial_workbook(os.path.join(BROKEN_DIR, "体验测评记录表.xlsx"), broken=True)

    print("✅ Generated clean demo Excels in:", CLEAN_DIR)
    print("✅ Generated broken demo Excels in:", BROKEN_DIR)


if __name__ == "__main__":
    main()
