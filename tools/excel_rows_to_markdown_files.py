from __future__ import annotations

from collections.abc import Generator
from typing import Any

import requests
from dify_plugin import Tool
from dify_plugin.entities.tool import ToolInvokeMessage

from excel_converter import convert_workbook_bytes


class ExcelRowsToMarkdownFilesTool(Tool):
    def _invoke(self, tool_parameters: dict[str, Any]) -> Generator[ToolInvokeMessage, None, None]:
        excel_file = tool_parameters.get("excel_file")
        if excel_file is None:
            raise ValueError("excel_file 不能为空")

        file_name = _file_attribute(excel_file, "filename", "name")
        extension = _file_attribute(excel_file, "extension").lower()
        if not extension and "." in file_name:
            extension = "." + file_name.rsplit(".", 1)[-1].lower()
        if extension not in {".xlsx", "xlsx"}:
            raise ValueError("仅支持 .xlsx 文件")

        header_level = int(tool_parameters.get("header_level") or 2)
        filename_column_count = int(tool_parameters.get("filename_column_count") or 2)
        if filename_column_count <= 0:
            raise ValueError("filename_column_count 必须是正整数")
        sheet_names = _parse_sheet_names(str(tool_parameters.get("sheet_names") or ""))
        excel_bytes = _read_file_bytes(excel_file)
        generated = convert_workbook_bytes(
            excel_bytes,
            sheet_names or None,
            header_level,
            source_file_name=file_name,
            filename_column_count=filename_column_count,
        )

        manifest: list[dict[str, Any]] = []
        for index, item in enumerate(generated):
            yield self.create_blob_message(
                blob=item.content.encode("utf-8"),
                meta={
                    "mime_type": "text/markdown",
                    "filename": item.file_name,
                },
            )
            manifest_item = {
                "index": index,
                "sheet_name": item.sheet_name,
                "excel_row_number": item.excel_row_number,
                "file_name": item.file_name,
                "status": "success",
                "error": "",
            }
            manifest.append(manifest_item)
            # Dify 将多条 JSON message 聚合为 Tool 的 json 数组。
            # 每行单独返回，避免一次返回 list 后形成 [[...]]。
            yield self.create_json_message(manifest_item)

        yield self.create_text_message(f"共生成 {len(generated)} 个 Markdown 文件")


def _parse_sheet_names(value: str) -> list[str]:
    names = [item.strip() for item in value.split(",") if item.strip()]
    if len(names) != len(set(names)):
        raise ValueError("sheet_names 不允许重复")
    return names


def _file_attribute(file_object: Any, *names: str) -> str:
    for name in names:
        value = getattr(file_object, name, None)
        if value:
            return str(value).strip()
        if isinstance(file_object, dict) and file_object.get(name):
            return str(file_object[name]).strip()
    return ""


def _read_file_bytes(file_object: Any) -> bytes:
    blob = getattr(file_object, "blob", None)
    if isinstance(blob, bytes):
        return blob
    if isinstance(file_object, dict) and isinstance(file_object.get("blob"), bytes):
        return file_object["blob"]

    reader = getattr(file_object, "read", None)
    if callable(reader):
        content = reader()
        if isinstance(content, bytes):
            return content

    url = _file_attribute(file_object, "url", "remote_url")
    if not url:
        raise ValueError("无法读取上传的 Excel 文件内容")
    response = requests.get(url, timeout=120)
    response.raise_for_status()
    if not response.content:
        raise ValueError("Excel 文件内容为空")
    return response.content
