#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Core unit tests for 01-excel-ops-guard."""

from __future__ import annotations

import hashlib
import os
import shutil
import subprocess
import sys
import tempfile
import unittest

import openpyxl

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ENGINE_DIR = os.path.join(REPO_ROOT, "engine")
TOOLS_DIR = os.path.join(REPO_ROOT, "tools")
SAMPLES_DIR = os.path.join(REPO_ROOT, "samples")

sys.path.insert(0, ENGINE_DIR)
sys.path.insert(0, TOOLS_DIR)

from logic_checks import check_experience_judgment, load_rules  # noqa: E402
from schema_checks import Checker  # noqa: E402
import safe_xlsx  # noqa: E402


def _sha256(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


class TestOpsGuard(unittest.TestCase):
    def test_01_experience_success_2d_judgment(self):
        """二维体验成功判定：<=14分且踩坑<=2 或 <=18分且踩坑=0。"""
        rules = load_rules()
        chk = Checker("test")
        mock_sd = type(
            "MockSD",
            (),
            {
                "sheet": "体验与跟单中枢",
                "rows": [
                    {"序号": 1, "成员姓名": "甲", "用时MIN": 14, "踩坑数": 2, "SOP体验成功": "✅ 是"},
                    {"序号": 2, "成员姓名": "乙", "用时MIN": 18, "踩坑数": 0, "SOP体验成功": "✅ 是"},
                    {"序号": 3, "成员姓名": "丙", "用时MIN": 17, "踩坑数": 4, "SOP体验成功": "✅ 是"},
                ],
                "has": lambda self, col: col in {"序号", "成员姓名", "用时MIN", "踩坑数", "SOP体验成功"},
                "row_no": lambda self, idx: 7 + idx,
            },
        )()
        check_experience_judgment(chk, mock_sd, rules)
        errs = [i for i in chk.issues if i.level == "ERROR"]
        self.assertEqual(len(errs), 1)
        self.assertEqual(errs[0].code, "AIOPS-047")
        self.assertIn("行9", errs[0].where)

    def test_02_clean_sample_exit_zero(self):
        """clean 样本运行断言引擎必须返回退出码 0。"""
        res = subprocess.run(
            [
                sys.executable,
                os.path.join(ENGINE_DIR, "run_checks.py"),
                "--data-dir",
                os.path.join(SAMPLES_DIR, "clean"),
                "--logic",
                "--no-report",
            ],
            capture_output=True,
            text=True,
        )
        self.assertEqual(res.returncode, 0, msg=res.stdout + res.stderr)
        self.assertIn("ERROR  0", res.stdout)

    def test_03_broken_sample_exit_one_and_hits_defects(self):
        """broken 样本必须返回退出码 1 且命中全部预埋缺陷。"""
        res = subprocess.run(
            [
                sys.executable,
                os.path.join(ENGINE_DIR, "run_checks.py"),
                "--data-dir",
                os.path.join(SAMPLES_DIR, "broken"),
                "--logic",
                "--no-report",
            ],
            capture_output=True,
            text=True,
        )
        self.assertEqual(res.returncode, 1, msg=res.stdout + res.stderr)
        for code in ("AIOPS-011", "AIOPS-030", "AIOPS-040", "AIOPS-045", "AIOPS-047", "AIOPS-110"):
            self.assertIn(code, res.stdout)

    def test_04_readonly_sha256_invariance(self):
        """断言引擎全程只读：运行前后所有 xlsx 文件 SHA-256 必须完全一致。"""
        clean_dir = os.path.join(SAMPLES_DIR, "clean")
        files = [os.path.join(clean_dir, f) for f in os.listdir(clean_dir) if f.endswith(".xlsx")]
        before = {p: _sha256(p) for p in files}
        subprocess.run(
            [
                sys.executable,
                os.path.join(ENGINE_DIR, "run_checks.py"),
                "--data-dir",
                clean_dir,
                "--logic",
                "--no-report",
            ],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        after = {p: _sha256(p) for p in files}
        self.assertEqual(before, after)

    def test_05_safe_xlsx_check_and_repair(self):
        """safe_xlsx.py 可检测条件格式缺失并从完好副本无损修复。"""
        with tempfile.TemporaryDirectory() as tmp:
            src = os.path.join(tmp, "src.xlsx")
            dst = os.path.join(tmp, "dst.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws["A1"] = "OK"
            from openpyxl.formatting.rule import FormulaRule
            from openpyxl.styles import PatternFill

            ws.conditional_formatting.add(
                "A1:A5",
                FormulaRule(formula=['A1="OK"'], fill=PatternFill("solid", start_color="FFDCFCE7", end_color="FFDCFCE7")),
            )
            wb.save(src)
            shutil.copy2(src, dst)

            # 破坏 dst 的 dxf fill 颜色
            wb_bad = openpyxl.load_workbook(dst)
            ws_bad = wb_bad.active
            for cf in ws_bad.conditional_formatting:
                for rule in cf.rules:
                    if rule.dxf and rule.dxf.fill:
                        rule.dxf.fill = PatternFill(fill_type=None)
            wb_bad.save(dst)

            tot, bad_f, bad_c = safe_xlsx._health(dst)
            self.assertEqual(tot, 1)
            self.assertEqual(bad_c, 1)

            rc = safe_xlsx._cmd_repair(type("Args", (), {"file": dst, "src": src, "auto": False})())
            self.assertEqual(rc, 0)
            tot2, bad_f2, bad_c2 = safe_xlsx._health(dst)
            self.assertEqual((tot2, bad_f2, bad_c2), (1, 0, 0))


if __name__ == "__main__":
    unittest.main(verbosity=2)
