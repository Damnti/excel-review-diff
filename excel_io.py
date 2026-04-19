from __future__ import annotations

from io import BytesIO
from typing import Any, Dict, Iterable, List, Set

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.worksheet import Worksheet

from models import ComparisonResult, OutputRow, SERVICE_COLUMNS, WarningRecord, WorkbookData


STATUS_FILL_COLORS = {
    "added": "C6EFCE",  # светло-зеленый
    "removed": "FFF2CC",  # светло-желтый
    "inconsistent_removal": "F4CCCC",  # светло-красный
}

WARNING_COLUMNS = ["warning_type", "workbook_side", "sheet_name", "row_number", "details"]


def read_workbook(file_bytes: bytes) -> WorkbookData:
    try:
        excel_file = pd.ExcelFile(BytesIO(file_bytes), engine="openpyxl")
    except Exception as exc:  # pragma: no cover - зависит от входного файла
        raise ValueError(f"Не удалось открыть Excel-файл: {exc}") from exc

    sheets: Dict[str, pd.DataFrame] = {}
    for sheet_name in excel_file.sheet_names:
        df = excel_file.parse(sheet_name=sheet_name, dtype=object)
        df.columns = [_normalize_column_name(c, idx) for idx, c in enumerate(df.columns)]
        sheets[sheet_name] = df

    return WorkbookData(sheet_names=list(excel_file.sheet_names), sheets=sheets)


def collect_columns(file_bytes: bytes) -> List[str]:
    try:
        excel_file = pd.ExcelFile(BytesIO(file_bytes), engine="openpyxl")
    except Exception as exc:  # pragma: no cover - зависит от входного файла
        raise ValueError(f"Не удалось прочитать колонки Excel-файла: {exc}") from exc

    all_columns: Set[str] = set()
    for sheet_name in excel_file.sheet_names:
        header_df = excel_file.parse(sheet_name=sheet_name, nrows=0, dtype=object)
        columns = [_normalize_column_name(c, idx) for idx, c in enumerate(header_df.columns)]
        all_columns.update(columns)
    return sorted(all_columns)


def build_review_workbook(comparison: ComparisonResult) -> bytes:
    workbook = Workbook()
    default_sheet = workbook.active
    workbook.remove(default_sheet)

    used_titles: Set[str] = {"__warnings"}
    for sheet_name in comparison.sheet_order:
        rows = comparison.sheet_rows.get(sheet_name, [])
        must_create_empty = sheet_name in comparison.required_empty_sheets
        if not rows and not must_create_empty:
            continue

        safe_name = _safe_sheet_title(sheet_name, used_titles, reserved={"__warnings"})
        used_titles.add(safe_name)

        ws = workbook.create_sheet(title=safe_name)
        _write_data_sheet(ws, comparison.sheet_column_order.get(sheet_name, []), rows)

    ws_warnings = workbook.create_sheet(title="__warnings")
    _write_warnings_sheet(ws_warnings, comparison.warnings)

    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def _write_data_sheet(ws: Worksheet, base_columns: List[str], rows: List[OutputRow]) -> None:
    headers = base_columns + SERVICE_COLUMNS
    ws.append(headers)
    _style_header_row(ws, len(headers))

    for output_row in rows:
        row_payload = [_excel_cell(output_row.data.get(col, "")) for col in base_columns]
        row_payload.extend(
            [
                output_row.diff_status,
                output_row.key_type,
                output_row.compare_key,
                output_row.row_source,
                output_row.source_row_number,
            ]
        )
        ws.append(row_payload)
        _colorize_row(ws, ws.max_row, len(headers), output_row.diff_status)

    ws.freeze_panes = "A2"


def _write_warnings_sheet(ws: Worksheet, warnings: Iterable[WarningRecord]) -> None:
    ws.append(WARNING_COLUMNS)
    _style_header_row(ws, len(WARNING_COLUMNS))
    for warning in warnings:
        ws.append(
            [
                warning.warning_type,
                warning.workbook_side,
                warning.sheet_name,
                warning.row_number if warning.row_number is not None else "",
                warning.details,
            ]
        )
    ws.freeze_panes = "A2"


def _style_header_row(ws: Worksheet, column_count: int) -> None:
    for col in range(1, column_count + 1):
        cell = ws.cell(row=1, column=col)
        cell.font = Font(bold=True)


def _colorize_row(ws: Worksheet, row_number: int, column_count: int, status: str) -> None:
    fill_color = STATUS_FILL_COLORS.get(status)
    if not fill_color:
        return
    fill = PatternFill(fill_type="solid", fgColor=fill_color)
    for col in range(1, column_count + 1):
        ws.cell(row=row_number, column=col).fill = fill


def _safe_sheet_title(name: str, used_titles: Set[str], reserved: Set[str] | None = None) -> str:
    reserved = reserved or set()
    invalid = set('[]:*?/\\')
    cleaned = "".join("_" if ch in invalid else ch for ch in str(name))
    cleaned = cleaned.strip() or "Sheet"
    if cleaned in reserved:
        cleaned = f"{cleaned}_data"

    candidate = cleaned[:31]
    counter = 1
    while candidate in used_titles:
        suffix = f"_{counter}"
        candidate = f"{cleaned[: 31 - len(suffix)]}{suffix}"
        counter += 1
    return candidate


def _normalize_column_name(column: Any, index: int) -> str:
    if column is None:
        return f"column_{index + 1}"
    try:
        if pd.isna(column):
            return f"column_{index + 1}"
    except TypeError:
        pass
    normalized = str(column).strip()
    return normalized if normalized else f"column_{index + 1}"


def _excel_cell(value: Any) -> Any:
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except TypeError:
        pass
    return value
