import sys
import ast
import unittest
from io import BytesIO
from pathlib import Path

from openpyxl import Workbook


PLUGIN_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PLUGIN_ROOT))

from excel_converter import convert_workbook_bytes  # noqa: E402


def workbook_bytes(two_level: bool = True) -> bytes:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "产品"
    if two_level:
        sheet.append(["基本信息", "基本信息", "临床信息"])
        sheet.append(["产品线", "产品名", "说明"])
    else:
        sheet.append(["产品线", "产品名", "说明"])
    sheet.append(["外科", "吻合器", "第一行"])
    sheet.append(["外科", "吻合器", "第二行"])
    sheet.append([None, None, None])
    stream = BytesIO()
    workbook.save(stream)
    workbook.close()
    return stream.getvalue()


def workbook_with_wps_reserved_sheet() -> bytes:
    workbook = Workbook()
    business = workbook.active
    business.title = "产品"
    business.append(["产品线", "产品名", "说明"])
    business.append(["外科", "吻合器", "业务内容"])
    reserved = workbook.create_sheet("WpsReserved_CellImgList")
    reserved.append(["内部数据"])
    hidden = workbook.create_sheet("隐藏表")
    hidden.sheet_state = "hidden"
    hidden.append(["A", "B", "C"])
    hidden.append(["1", "2", "3"])
    stream = BytesIO()
    workbook.save(stream)
    workbook.close()
    return stream.getvalue()


class ExcelConverterTest(unittest.TestCase):
    def test_two_level_header_and_duplicate_names(self) -> None:
        files = convert_workbook_bytes(
            workbook_bytes(),
            header_level=2,
            source_file_name="外科产品资料.xlsx",
        )
        self.assertEqual(
            ["外科产品资料-产品-外科-吻合器.md", "外科产品资料-产品-外科-吻合器_2.md"],
            [item.file_name for item in files],
        )
        self.assertIn("# 基本信息", files[0].content)
        self.assertIn("## 产品名", files[0].content)
        self.assertIn("第一行", files[0].content)
        self.assertEqual(3, files[0].excel_row_number)

    def test_single_level_header(self) -> None:
        files = convert_workbook_bytes(
            workbook_bytes(two_level=False),
            header_level=1,
            source_file_name="外科产品资料.xlsx",
        )
        self.assertIn("## 产品线", files[0].content)
        self.assertNotIn("# 基本信息", files[0].content)
        self.assertFalse(
            any(line.startswith("# ") for line in files[0].content.splitlines()),
            files[0].content,
        )

    def test_filename_can_use_first_three_columns(self) -> None:
        files = convert_workbook_bytes(
            workbook_bytes(),
            header_level=2,
            source_file_name="外科产品资料.xlsx",
            filename_column_count=3,
        )
        self.assertEqual("外科产品资料-产品-外科-吻合器-第一行.md", files[0].file_name)

    def test_auto_selection_skips_wps_reserved_and_hidden_sheets(self) -> None:
        files = convert_workbook_bytes(
            workbook_with_wps_reserved_sheet(),
            header_level=1,
            source_file_name="ACM_测试excel.xlsx",
            filename_column_count=3,
        )
        self.assertEqual(1, len(files))
        self.assertEqual("产品", files[0].sheet_name)
        self.assertEqual("ACM_测试excel-产品-外科-吻合器-业务内容.md", files[0].file_name)

    def test_explicit_reserved_sheet_still_uses_strict_validation(self) -> None:
        with self.assertRaisesRegex(ValueError, "只有 1 列"):
            convert_workbook_bytes(
                workbook_with_wps_reserved_sheet(),
                target_sheet_names=["WpsReserved_CellImgList"],
                header_level=1,
                source_file_name="ACM_测试excel.xlsx",
                filename_column_count=3,
            )

    def test_dynamic_tool_parameters_are_workflow_mappable(self) -> None:
        tool_yaml = (PLUGIN_ROOT / "tools" / "excel_rows_to_markdown_files.yaml").read_text(
            encoding="utf-8"
        )
        self.assertEqual(4, tool_yaml.count("form: llm"))
        self.assertNotIn("form: form", tool_yaml)

    def test_missing_sheet_fails(self) -> None:
        with self.assertRaisesRegex(ValueError, "工作表不存在"):
            convert_workbook_bytes(workbook_bytes(), ["不存在"], 2)

    def test_tool_uses_current_blob_message_signature(self) -> None:
        tool_path = PLUGIN_ROOT / "tools" / "excel_rows_to_markdown_files.py"
        source = tool_path.read_text(encoding="utf-8")
        tree = ast.parse(source)
        calls = [
            node
            for node in ast.walk(tree)
            if isinstance(node, ast.Call)
            and isinstance(node.func, ast.Attribute)
            and node.func.attr == "create_blob_message"
        ]
        self.assertEqual(1, len(calls))
        keyword_names = {keyword.arg for keyword in calls[0].keywords}
        self.assertEqual({"blob", "meta"}, keyword_names)
        self.assertNotIn("save_as", source)
        self.assertIn('"filename": item.file_name', source)
        self.assertIn("self.create_json_message(manifest_item)", source)
        self.assertNotIn("self.create_json_message(manifest)", source)


if __name__ == "__main__":
    unittest.main()
