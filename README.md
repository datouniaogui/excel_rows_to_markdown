# Excel Rows to Markdown Dify Tool Plugin

This plugin converts every non-empty row of an uploaded `.xlsx` workbook into an independent UTF-8 Markdown file.

Plugin version: `0.0.8`.

When `sheet_names` is empty, only visible business worksheets are processed. Hidden worksheets and WPS internal worksheets such as `WpsReserved_CellImgList` are skipped.

Generated files use the following naming convention:

```text
ExcelName-SheetName-Column1-Column2.md
```

Set `filename_column_count=3` to use `ExcelName-SheetName-Column1-Column2-Column3.md`.

## Inputs

- `excel_file`: required Dify file object; only `.xlsx` is accepted.
- `header_level`: `1` or `2`; defaults to `2`.
- `sheet_names`: optional comma-separated sheet names; empty means all sheets.

## Outputs

- `files`: Dify standard file output; one `text/markdown` file per data row.
- `json`: manifest array aligned with the `files` output order.
- `text`: conversion summary.

## Development

```bash
cp .env.example .env
python3.12 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python -m main
```

Install the Dify CLI before packaging:

```bash
dify plugin package ./excel_rows_to_markdown
```
