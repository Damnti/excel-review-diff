from __future__ import annotations

from collections import defaultdict
from typing import Any, Dict, Iterable, List, Optional, Set, Tuple

import pandas as pd

from models import (
    ColumnSelection,
    ComparisonResult,
    ComparisonSummary,
    InconsistentKeyInfo,
    OutputRow,
    ParsedSheet,
    RowRecord,
    WarningRecord,
    WorkbookData,
)


def compare_workbooks(
    old_workbook: WorkbookData,
    new_workbook: WorkbookData,
    columns: ColumnSelection,
) -> ComparisonResult:
    warnings: List[WarningRecord] = []

    parsed_old = _parse_workbook(old_workbook, "old_file", columns, warnings)
    parsed_new = _parse_workbook(new_workbook, "new_file", columns, warnings)

    old_sheet_set = set(old_workbook.sheet_names)
    new_sheet_set = set(new_workbook.sheet_names)

    common_sheets = old_sheet_set & new_sheet_set
    old_only_sheets = old_sheet_set - new_sheet_set
    new_only_sheets = new_sheet_set - old_sheet_set

    for sheet_name in sorted(old_only_sheets):
        warnings.append(
            WarningRecord(
                warning_type="old_only_sheet",
                workbook_side="old_file",
                sheet_name=sheet_name,
                row_number=None,
                details="Лист присутствует только в старом файле.",
            )
        )
    for sheet_name in sorted(new_only_sheets):
        warnings.append(
            WarningRecord(
                warning_type="new_only_sheet",
                workbook_side="new_file",
                sheet_name=sheet_name,
                row_number=None,
                details="Лист присутствует только в новом файле.",
            )
        )

    inconsistent_keys = _find_inconsistent_keys(parsed_old, parsed_new)

    sheet_rows: Dict[str, List[OutputRow]] = defaultdict(list)
    row_dedup: Set[Tuple[str, str, str, int, str]] = set()

    def add_rows(sheet_name: str, rows: Iterable[RowRecord], status: str) -> None:
        for row in rows:
            row_id = (
                sheet_name,
                status,
                row.row_source,
                row.source_row_number,
                row.compare_key,
            )
            if row_id in row_dedup:
                continue
            row_dedup.add(row_id)
            sheet_rows[sheet_name].append(
                OutputRow(
                    sheet_name=sheet_name,
                    data=row.data,
                    diff_status=status,
                    key_type=row.key_type,
                    compare_key=row.compare_key,
                    row_source=row.row_source,
                    source_row_number=row.source_row_number,
                )
            )

    for sheet_name in sorted(common_sheets):
        old_sheet = parsed_old[sheet_name]
        new_sheet = parsed_new[sheet_name]
        old_keys = set(old_sheet.rows_by_key.keys())
        new_keys = set(new_sheet.rows_by_key.keys())

        added_keys = new_keys - old_keys
        removed_keys = old_keys - new_keys

        add_rows(
            sheet_name,
            (r for r in new_sheet.rows_in_order if r.compare_key in added_keys),
            status="added",
        )

        def removed_status_for_key(compare_key: str) -> str:
            key_info = inconsistent_keys.get(compare_key)
            if key_info and sheet_name in key_info.removed_sheets:
                return "inconsistent_removal"
            return "removed"

        for row in old_sheet.rows_in_order:
            if row.compare_key in removed_keys:
                add_rows(
                    sheet_name,
                    [row],
                    status=removed_status_for_key(row.compare_key),
                )

    for sheet_name in sorted(old_only_sheets):
        old_sheet = parsed_old[sheet_name]
        for row in old_sheet.rows_in_order:
            key_info = inconsistent_keys.get(row.compare_key)
            status = "removed"
            if key_info and sheet_name in key_info.removed_sheets:
                status = "inconsistent_removal"
            add_rows(sheet_name, [row], status=status)

    for sheet_name in sorted(new_only_sheets):
        new_sheet = parsed_new[sheet_name]
        add_rows(sheet_name, new_sheet.rows_in_order, status="added")

    # Для inconsistent_removal нужно добавить строки из нового файла с листов, где сущность осталась.
    for compare_key, key_info in inconsistent_keys.items():
        for sheet_name in sorted(key_info.remaining_sheets):
            new_sheet = parsed_new.get(sheet_name)
            if not new_sheet:
                continue
            staying_rows = [
                row
                for row in new_sheet.rows_in_order
                if row.compare_key == compare_key
            ]
            add_rows(sheet_name, staying_rows, status="inconsistent_removal")

    sheet_order = _build_sheet_order(old_workbook.sheet_names, new_workbook.sheet_names)
    sheet_column_order = _build_sheet_column_order(old_workbook, new_workbook, sheet_order)

    all_output_rows = [row for rows in sheet_rows.values() for row in rows]
    added_count = sum(1 for row in all_output_rows if row.diff_status == "added")
    removed_count = sum(1 for row in all_output_rows if row.diff_status == "removed")
    inconsistent_count = sum(
        1 for row in all_output_rows if row.diff_status == "inconsistent_removal"
    )

    summary = ComparisonSummary(
        old_sheet_count=len(old_sheet_set),
        new_sheet_count=len(new_sheet_set),
        common_sheet_count=len(common_sheets),
        old_only_sheet_count=len(old_only_sheets),
        new_only_sheet_count=len(new_only_sheets),
        added_count=added_count,
        removed_count=removed_count,
        inconsistent_removal_count=inconsistent_count,
        warnings_count=len(warnings),
    )

    return ComparisonResult(
        summary=summary,
        warnings=warnings,
        sheet_rows=dict(sheet_rows),
        sheet_column_order=sheet_column_order,
        required_empty_sheets=set(old_only_sheets) | set(new_only_sheets),
        sheet_order=sheet_order,
    )


def _parse_workbook(
    workbook: WorkbookData,
    side: str,
    columns: ColumnSelection,
    warnings: List[WarningRecord],
) -> Dict[str, ParsedSheet]:
    parsed: Dict[str, ParsedSheet] = {}
    key_candidates = [columns.url_column, columns.media_column, columns.title_column]

    for sheet_name in workbook.sheet_names:
        df = workbook.sheets[sheet_name]
        sheet_columns = [str(col) for col in df.columns]
        rows_by_key: Dict[str, List[RowRecord]] = defaultdict(list)
        rows_in_order: List[RowRecord] = []

        missing_columns = [column for column in key_candidates if column not in sheet_columns]
        if missing_columns:
            warnings.append(
                WarningRecord(
                    warning_type="missing_column",
                    workbook_side=side,
                    sheet_name=sheet_name,
                    row_number=None,
                    details=f"Отсутствуют колонки: {', '.join(missing_columns)}",
                )
            )

        fallback_key_rows: Dict[str, List[int]] = defaultdict(list)

        for idx, row in df.iterrows():
            row_number = int(idx) + 2
            row_values = {col: _clean_cell_value(row.get(col)) for col in sheet_columns}

            if _is_empty_row(row_values):
                continue

            url_value = _normalize_text(row_values.get(columns.url_column))
            media_value = _normalize_text(row_values.get(columns.media_column))
            title_value = _normalize_text(row_values.get(columns.title_column))

            key_data = _build_compare_key(url_value, media_value, title_value)
            if key_data is None:
                warnings.append(
                    WarningRecord(
                        warning_type="invalid_key",
                        workbook_side=side,
                        sheet_name=sheet_name,
                        row_number=row_number,
                        details=(
                            "Нельзя собрать ключ сравнения: URL пустой, и одно из "
                            "полей СМИ/Заголовок пустое."
                        ),
                    )
                )
                continue

            key_type, compare_key = key_data
            row_record = RowRecord(
                sheet_name=sheet_name,
                source_row_number=row_number,
                row_source=side,
                key_type=key_type,
                compare_key=compare_key,
                data=row_values,
            )
            rows_by_key[compare_key].append(row_record)
            rows_in_order.append(row_record)

            if key_type == "media_title":
                fallback_key_rows[compare_key].append(row_number)

        for fallback_key, row_numbers in fallback_key_rows.items():
            if len(row_numbers) > 1:
                warnings.append(
                    WarningRecord(
                        warning_type="duplicate_fallback_key",
                        workbook_side=side,
                        sheet_name=sheet_name,
                        row_number=None,
                        details=(
                            f"Ключ '{fallback_key}' повторяется. "
                            f"Строки: {', '.join(str(n) for n in row_numbers)}"
                        ),
                    )
                )

        parsed[sheet_name] = ParsedSheet(
            name=sheet_name,
            columns=sheet_columns,
            rows_in_order=rows_in_order,
            rows_by_key=dict(rows_by_key),
        )

    return parsed


def _find_inconsistent_keys(
    parsed_old: Dict[str, ParsedSheet],
    parsed_new: Dict[str, ParsedSheet],
) -> Dict[str, InconsistentKeyInfo]:
    old_key_to_sheets: Dict[str, Set[str]] = defaultdict(set)
    new_key_to_sheets: Dict[str, Set[str]] = defaultdict(set)

    for sheet_name, parsed_sheet in parsed_old.items():
        for compare_key in parsed_sheet.rows_by_key.keys():
            old_key_to_sheets[compare_key].add(sheet_name)

    for sheet_name, parsed_sheet in parsed_new.items():
        for compare_key in parsed_sheet.rows_by_key.keys():
            new_key_to_sheets[compare_key].add(sheet_name)

    inconsistent: Dict[str, InconsistentKeyInfo] = {}
    for compare_key, old_sheets in old_key_to_sheets.items():
        if len(old_sheets) <= 1:
            continue

        new_sheets = new_key_to_sheets.get(compare_key, set())
        removed_sheets = old_sheets - new_sheets
        remaining_sheets = old_sheets & new_sheets

        if removed_sheets and remaining_sheets:
            inconsistent[compare_key] = InconsistentKeyInfo(
                removed_sheets=removed_sheets,
                remaining_sheets=remaining_sheets,
            )

    return inconsistent


def _build_sheet_order(old_sheet_names: List[str], new_sheet_names: List[str]) -> List[str]:
    ordered: List[str] = []
    seen: Set[str] = set()
    for sheet_name in old_sheet_names + new_sheet_names:
        if sheet_name in seen:
            continue
        seen.add(sheet_name)
        ordered.append(sheet_name)
    return ordered


def _build_sheet_column_order(
    old_workbook: WorkbookData,
    new_workbook: WorkbookData,
    sheet_order: List[str],
) -> Dict[str, List[str]]:
    result: Dict[str, List[str]] = {}
    for sheet_name in sheet_order:
        old_df = old_workbook.sheets.get(sheet_name)
        new_df = new_workbook.sheets.get(sheet_name)

        if new_df is not None:
            columns = [str(col) for col in new_df.columns]
            if old_df is not None:
                old_columns = [str(col) for col in old_df.columns]
                for col in old_columns:
                    if col not in columns:
                        columns.append(col)
            result[sheet_name] = columns
            continue

        if old_df is not None:
            result[sheet_name] = [str(col) for col in old_df.columns]
        else:
            result[sheet_name] = []
    return result


def _build_compare_key(
    url_value: str, media_value: str, title_value: str
) -> Optional[Tuple[str, str]]:
    if url_value:
        return ("url", url_value)
    if media_value and title_value:
        return ("media_title", f"{media_value} || {title_value}")
    return None


def _is_empty_row(row_values: Dict[str, Any]) -> bool:
    for value in row_values.values():
        if isinstance(value, str):
            if value.strip() != "":
                return False
            continue
        if value is None:
            continue
        try:
            if pd.isna(value):
                continue
        except TypeError:
            pass
        return False
    return True


def _normalize_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        return value.strip()
    try:
        if pd.isna(value):
            return ""
    except TypeError:
        pass
    return str(value).strip()


def _clean_cell_value(value: Any) -> Any:
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except TypeError:
        pass
    return value
