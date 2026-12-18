#!/usr/bin/env python3
"""End-to-end unit tests for build_academic_docx.py, validate_academic_docx.py, and code_to_prose_checklist."""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

KIT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(KIT_DIR))

import build_academic_docx as builder  # noqa: E402
import validate_academic_docx as validator  # noqa: E402

PNG_1X1_A = (
    b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
    b"\x08\x06\x00\x00\x00\x1f\x15\xc4\x89\x00\x00\x00\nIDATx\x9cc\x00\x01"
    b"\x00\x00\x05\x00\x01\r\n-\xb4\x00\x00\x00\x00IEND\xaeB`\x82"
)
PNG_1X1_B = (
    b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
    b"\x08\x02\x00\x00\x00\x90wS\xde\x00\x00\x00\x0cIDATx\x9cc\xf8\xcf\xc0"
    b"\x00\x00\x03\x01\x01\x00\x18\xdd\x8d\xb0\x00\x00\x00\x00IEND\xaeB`\x82"
)


def resolve_officecli() -> str | None:
    found = shutil.which("officecli")
    if found:
        return found
    fallback = Path.home() / ".local" / "bin" / "officecli"
    return str(fallback) if fallback.exists() else None


def require_or_skip_officecli(case: unittest.TestCase) -> str:
    ocli_bin = resolve_officecli()
    if ocli_bin is not None:
        return ocli_bin
    if os.environ.get("OFFICECLI_REQUIRED") == "1":
        case.fail("OFFICECLI_REQUIRED=1 but officecli binary not found in PATH or ~/.local/bin/officecli")
    case.skipTest("officecli binary not installed on this test runner")


def resolve_checklist_template() -> Path:
    asset_copy = KIT_DIR.parent / "assets" / "code_to_prose_checklist.template.json"
    if asset_copy.exists():
        return asset_copy
    return KIT_DIR / "code_to_prose_checklist.template.json"


class AcademicCleanDeliveryTests(unittest.TestCase):
    def _build_sample_docx(self, tmp: Path) -> tuple[Path, Path, Path, Path]:
        f1, f2 = tmp / "f1.png", tmp / "f2.png"
        f1.write_bytes(PNG_1X1_A)
        f2.write_bytes(PNG_1X1_B)
        md = tmp / "paper.md"
        md.write_text(
            "\n".join([
                "# 中国家庭代际关系类型的跨期演变",
                "摘 要：本研究基于跨期追踪调查检验代际关系类型转移，按接触机会优先选取最多10个子女槽，未另设低龄截断，顶档15,000元双标当年价与不变价，满意度高分代表更满意。",
                "关键词：代际关系；潜在转变分析；家庭结构",
                "## 一、研究设计",
                "### 表 1 模型拟合指标对比",
                "| | 模型A<BR/>(LL) | 模型B<br/>(BIC) |",
                "| :--- | ---: | ---: |",
                "| 基准组 | -123,456.78 | 248,912.34 |",
                "注：表中数据均按单次舍入计算。",
                f"![图 1 潜剖面分布]({f1})",
                f"![图 2 跨期转移流向]({f2})",
                "## 参考文献",
                "费孝通，1983，《家庭结构变动中的老年赡养问题》，《北京大学学报（哲学社会科学版）》第3期。",
            ]),
            encoding="utf-8",
        )
        out_docx = tmp / "paper.docx"
        res = builder.build_academic_docx(md, out_docx)
        self.assertEqual(res["status"], "OK")
        self.assertEqual(res["tables"], 1)
        self.assertEqual(res["figures"], 2)
        return out_docx, f1, f2, resolve_checklist_template()

    def test_01_empty_edge_cells_preserved(self):
        row = builder.parse_md_row("| | 指标A | 指标B | |")
        self.assertEqual(row, ["", "指标A", "指标B", ""])

    def test_02_nine_column_11char_numeric_nonnegative_widths(self):
        headers = ["调查与模型规格说明（含长中文标题）"] + [f"列{k}<BR/>(BIC/aBIC)" for k in range(1, 9)]
        rows = [
            ["CLASS 2016-2023 四期平衡面板三步潜转变模型"] + [f"-{100000 + k * 11111:.2f}" for k in range(1, 9)],
            ["CHARLS 2015-2020 三期四指标潜转变模型"] + [f"-{200000 + k * 12345:.2f}" for k in range(1, 9)],
        ]
        widths, font_pt, _ = builder.compute_col_widths_and_font(headers, rows, builder.BODY_WIDTH_DXA)
        self.assertEqual(len(widths), 9)
        self.assertEqual(sum(widths), builder.BODY_WIDTH_DXA)
        self.assertTrue(all(w >= builder.MIN_COL_FLOOR_DXA for w in widths), f"Bad widths: {widths}")
        self.assertLessEqual(font_pt, 8.5)

    def test_03_end_to_end_build_and_pure_python_validate(self):
        with tempfile.TemporaryDirectory() as td:
            out_docx, f1, f2, cl = self._build_sample_docx(Path(td))
            v_res = validator.inspect_docx(out_docx, [f1, f2], checklist_path=cl)
            self.assertTrue(v_res["pass"], json.dumps(v_res, ensure_ascii=False))

    def test_04_bold_in_body_prose_rejected(self):
        with tempfile.TemporaryDirectory() as td:
            tmp = Path(td)
            md = tmp / "bad.md"
            md.write_text("# 标题\n## 一、引言\n正文严禁出现**句内加粗口号**。\n", encoding="utf-8")
            with self.assertRaises(ValueError):
                builder.build_academic_docx(md, tmp / "bad.docx")

    def test_05_validator_11_selftests(self):
        self.assertEqual(validator.run_self_test(), 0)

    def test_06_officecli_positive_and_corrupted_record_negative_gates(self):
        ocli_bin = require_or_skip_officecli(self)
        with tempfile.TemporaryDirectory() as td:
            tmp = Path(td)
            good_docx, _, _, _ = self._build_sample_docx(tmp)
            # Never guard assertions behind `if rc == 0:`; positive must exit 0 unconditionally.
            ok_run = subprocess.run([ocli_bin, "validate", str(good_docx)], capture_output=True, text=True)
            self.assertEqual(ok_run.returncode, 0, f"officecli validate failed: {ok_run.stdout}\n{ok_run.stderr}")

            # Negative 1: corrupted OOXML schema attribute inside a valid zip container
            schema_bad = tmp / "corrupted_record.docx"
            with zipfile.ZipFile(good_docx, "r") as zin, zipfile.ZipFile(schema_bad, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename == "word/document.xml":
                        text = data.decode("utf-8").replace("<w:body>", '<w:body w:syntheticInvalidAttr="1">', 1)
                        data = text.encode("utf-8")
                    zout.writestr(item, data)
            bad_schema_run = subprocess.run([ocli_bin, "validate", str(schema_bad)], capture_output=True, text=True)
            self.assertNotEqual(bad_schema_run.returncode, 0, "corrupted_record.docx (invalid OOXML attr) unexpectedly passed")

            # Negative 2: non-zip payload
            zip_bad = tmp / "truncated_record.docx"
            zip_bad.write_bytes(b"not-a-valid-zip-docx-payload")
            bad_zip_run = subprocess.run([ocli_bin, "validate", str(zip_bad)], capture_output=True, text=True)
            self.assertNotEqual(bad_zip_run.returncode, 0, "truncated_record.docx unexpectedly passed")


if __name__ == "__main__":
    unittest.main()
