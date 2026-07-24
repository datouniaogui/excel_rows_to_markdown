from __future__ import annotations

import re
from collections import defaultdict
from dataclasses import dataclass
from io import BytesIO
from typing import Any, Iterable

from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet


@dataclass(frozen=True)
class MarkdownFile:
    sheet_name: str
    excel_row_number: int
    file_name: str
    content: str


def text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    return str(value).replace("\r\n", "\n").replace("\r", "\n").strip()


def heading(value: Any) -> str:
    return re.sub(r"\s+", " ", text(value)).strip()


def safe_filename_part(value: Any) -> str:
    result = text(value).replace("/", "／").replace("\\", "＼")
    result = re.sub(r'[\x00-\x1f:*?"<>|]', "-", result)
    result = result.rstrip(". ")
    return result or "未命名"


def merged_values(sheet: Worksheet) -> dict[tuple[int, int], Any]:
    result: dict[tuple[int, int], Any] = {}
    for merged_range in sheet.merged_cells.ranges:
        value = sheet.cell(merged_range.min_row, merged_range.min_col).value
        for row in range(merged_range.min_row, merged_range.max_row + 1):
            for column in range(merged_range.min_col, merged_range.max_col + 1):
                result[(row, column)] = value
    return result


def cell_value(sheet: Worksheet, merged: dict[tuple[int, int], Any], row: int, column: int) -> Any:
    return merged.get((row, column), sheet.cell(row, column).value)


def calc_header_end_row(sheet: Worksheet, merged: dict[tuple[int, int], Any], header_level: int) -> int:
    base_row = 2 if header_level == 2 else 1
    last_row = base_row
    for merged_range in sheet.merged_cells.ranges:
        if merged_range.min_row <= base_row <= merged_range.max_row:
            last_row = max(last_row, merged_range.max_row)
    return last_row


def meaningful_columns(sheet: Worksheet, merged: dict[tuple[int, int], Any], header_level: int) -> list[int]:
    target_row = 2 if header_level == 2 else 1
    return [
        column
        for column in range(1, sheet.max_column + 1)
        if heading(cell_value(sheet, merged, target_row, column))
    ]


def render_record(
    sheet: Worksheet,
    merged: dict[tuple[int, int], Any],
    columns: Iterable[int],
    row: int,
    header_level: int,
) -> str:
    lines: list[str] = []
    if header_level == 2:
        current_level_one = ""
        for column in columns:
            level_one = heading(cell_value(sheet, merged, 1, column))
            level_two = heading(cell_value(sheet, merged, 2, column))
            if level_one and level_one != current_level_one:
                current_level_one = level_one
                lines.extend((f"# {level_one}", ""))
            lines.extend((f"## {level_two}", "", text(cell_value(sheet, merged, row, column)), ""))
    else:
        for column in columns:
            field_name = heading(cell_value(sheet, merged, 1, column))
            lines.extend((f"## {field_name}", "", text(cell_value(sheet, merged, row, column)), ""))
    return "\n".join(lines).rstrip() + "\n"


def convert_workbook_bytes(
    excel_bytes: bytes,
    target_sheet_names: list[str] | None = None,
    header_level: int = 2,
    source_file_name: str = "",
    filename_column_count: int = 2,
) -> list[MarkdownFile]:
    if not excel_bytes:
        raise ValueError("Excel 文件内容为空")
    if header_level not in {1, 2}:
        raise ValueError("header_level 只能是 1 或 2")
    if filename_column_count <= 0:
        raise ValueError("filename_column_count 必须是正整数")

    workbook = load_workbook(BytesIO(excel_bytes), data_only=True, read_only=False)
    try:
        sheet_names = target_sheet_names or _auto_sheet_names(workbook)
        missing = [name for name in sheet_names if name not in workbook.sheetnames]
        if missing:
            raise ValueError(f"工作表不存在：{', '.join(missing)}")

        created: list[MarkdownFile] = []
        excel_name = safe_filename_part(_file_stem(source_file_name))
        global_counts: defaultdict[str, int] = defaultdict(int)
        for sheet_name in sheet_names:
            sheet = workbook[sheet_name]
            if filename_column_count > sheet.max_column:
                raise ValueError(
                    f"工作表 {sheet_name} 只有 {sheet.max_column} 列，"
                    f"无法取前 {filename_column_count} 列生成文件名"
                )
            merged = merged_values(sheet)
            columns = meaningful_columns(sheet, merged, header_level)
            if not columns:
                continue
            data_start = calc_header_end_row(sheet, merged, header_level) + 1
            for row in range(data_start, sheet.max_row + 1):
                row_values = [text(cell_value(sheet, merged, row, column)) for column in columns]
                if not any(row_values):
                    continue
                filename_values = [
                    cell_value(sheet, merged, row, column)
                    for column in range(1, filename_column_count + 1)
                ]
                base_name = "-".join(
                    [
                        excel_name,
                        safe_filename_part(sheet_name),
                        *(safe_filename_part(value) for value in filename_values),
                    ]
                )
                global_counts[base_name] += 1
                suffix = f"_{global_counts[base_name]}" if global_counts[base_name] > 1 else ""
                created.append(
                    MarkdownFile(
                        sheet_name=sheet_name,
                        excel_row_number=row,
                        file_name=f"{base_name}{suffix}.md",
                        content=render_record(sheet, merged, columns, row, header_level),
                    )
                )
        return created
    finally:
        workbook.close()


def _file_stem(file_name: str) -> str:
    normalized = text(file_name)
    if normalized.lower().endswith(".xlsx"):
        normalized = normalized[:-5]
    return normalized or "未命名Excel"


def _auto_sheet_names(workbook: Any) -> list[str]:
    names: list[str] = []
    for sheet in workbook.worksheets:
        name = str(sheet.title or "").strip()
        if not name:
            continue
        if sheet.sheet_state != "visible":
            continue
        if _is_reserved_sheet(name):
            continue
        names.append(name)
    return names


def _is_reserved_sheet(sheet_name: str) -> bool:
    normalized = sheet_name.strip().lower()
    return normalized.startswith("wpsreserved_")
