from __future__ import annotations

from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, patch
from zipfile import ZipFile

from lxml import etree
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.formula import ArrayFormula

from qt_app.services.excel_service import ExcelService


MAPPING = {name: name for name in ("测试名称", "验证点", "测试结果")}
SHEET = "xl/worksheets/sheet1.xml"


class ExcelWriteSafetyTests(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.path = Path(temp.name) / "多实例.xlsx"
        book = Workbook()
        book.active.append(["测试名称", "验证点", "备注", "测试结果"])
        book.active.append(["登录", "首页"])
        book.active.append(["退出", "登录页"])
        book.save(self.path)
        book.close()
        self.first = ExcelService(Mock())
        self.second = ExcelService(Mock())
        self.addCleanup(self.first.close)
        self.addCleanup(self.second.close)

    def assert_formula_protected(self, row):
        before = self.path.read_bytes()
        with self.assertRaisesRegex(ValueError, "公式"):
            self.first.load_all(self.path, {"Sheet": MAPPING})
        self.assertIsNone(self.first.workbook)
        with ZipFile(self.path) as archive:
            with self.assertRaisesRegex(ValueError, "公式"):
                ExcelService._patch_status_xml(archive.read(SHEET), [row], 4, "已执行")
        self.assertEqual(self.path.read_bytes(), before)

    def test_ordinary_formula_in_result_column_is_rejected(self):
        book = load_workbook(self.path)
        book.active["D3"] = '=IF(A3="退出","通过","失败")'
        book.save(self.path)
        book.close()
        self.assert_formula_protected(3)

    def test_shared_formula_anchor_and_dependents_are_preserved(self):
        with ZipFile(self.path) as archive:
            parts = {name: archive.read(name) for name in archive.namelist()}
        root = etree.fromstring(parts[SHEET])
        ns = "{" + root.nsmap[None] + "}"
        for index in (2, 3):
            row = root.find(f'.//{ns}row[@r="{index}"]')
            cell = etree.SubElement(row, ns + "c", r=f"D{index}")
            formula = etree.SubElement(cell, ns + "f", t="shared", si="0")
            if index == 2:
                formula.set("ref", "D2:D3")
                formula.text = "LEN(A2)"
            etree.SubElement(cell, ns + "v").text = "2"
        parts[SHEET] = etree.tostring(root)
        with ZipFile(self.path, "w") as archive:
            for name, data in parts.items():
                archive.writestr(name, data)
        self.assert_formula_protected(2)
        self.assert_formula_protected(3)
        book = load_workbook(self.path)
        self.assertEqual(book.active["D3"].value, "=LEN(A3)")
        book.close()

    def test_array_crossing_into_result_column_blocks_existing_queue_and_reload(self):
        self.first.load(self.path, MAPPING)
        book = load_workbook(self.path)
        book.active["C2"] = ArrayFormula("C2:D3", "=A2:B3")
        book.save(self.path)
        book.close()
        before = self.path.read_bytes()
        with self.assertRaisesRegex(ValueError, "公式区域 C2:D3"):
            self.first.validate_for_save()
        with self.assertRaisesRegex(ValueError, "公式区域 C2:D3"):
            self.first.mark_executed([3])
        self.assertEqual(self.path.read_bytes(), before)
        self.assert_formula_protected(3)

    def test_formula_outside_result_column_does_not_block_updates(self):
        book = load_workbook(self.path)
        book.active["C2"] = "=LEN(A2)"
        book.save(self.path)
        book.close()
        self.first.load(self.path, MAPPING)
        self.first.mark_executed([2])
        book = load_workbook(self.path)
        self.assertEqual(book.active["C2"].value, "=LEN(A2)")
        self.assertEqual(book.active["D2"].value, "已执行")
        book.close()

    def test_competing_writer_at_replace_is_rejected_then_must_reload(self):
        self.first.load(self.path, MAPPING)
        self.second.load(self.path, MAPPING)
        replace = Path.replace

        def competing_write(temporary, target):
            # Inject at the last possible moment, after the final stat check.
            with patch.object(Path, "replace", replace):
                with self.assertRaises(BlockingIOError):
                    self.second.mark_executed([3])
            return replace(temporary, target)

        with patch.object(Path, "replace", competing_write):
            self.first.mark_executed([2])
        self.assertIsNone(self.second.sheet["D3"].value)
        with self.assertRaisesRegex(ValueError, "请重新加载"):
            self.second.mark_executed([3])
        self.assertEqual([item.row_index for item in self.second.load(self.path, MAPPING)], [3])
        self.second.mark_executed([3])
        book = load_workbook(self.path)
        self.assertEqual([book.active[f"D{i}"].value for i in (2, 3)], ["已执行", "已执行"])
        book.close()

    def test_guard_prevents_other_process_writing_and_releases_after_exception(self):
        self.first.load(self.path, MAPPING)
        self.second.load(self.path, MAPPING)
        script = """
import sys
from pathlib import Path
from unittest.mock import Mock
from qt_app.services.excel_service import ExcelService
service = ExcelService(Mock())
path = Path(sys.argv[1])
service.load(path, service.preview(path).suggested_mapping)
try:
    service.mark_executed([3])
except BlockingIOError:
    print("busy")
finally:
    service.close()
"""
        with self.assertRaisesRegex(RuntimeError, "abort"):
            with self.first.save_guard():
                self.first.validate_for_save()
                with self.assertRaises(BlockingIOError):
                    self.second.validate_for_save()
                child = subprocess.run(
                    [sys.executable, "-c", script, str(self.path)],
                    cwd=Path(__file__).resolve().parents[1],
                    capture_output=True, text=True, timeout=20, check=True,
                )
                self.assertEqual(child.stdout.strip(), "busy")
                raise RuntimeError("abort")
        self.second.validate_for_save()
        with self.second.save_guard():
            self.second.mark_executed([3])
        self.assertEqual(self.second.sheet["D3"].value, "已执行")
