from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Set


SERVICE_COLUMNS = [
    "diff_status",
    "key_type",
    "compare_key",
    "row_source",
    "source_row_number",
]


@dataclass
class ColumnSelection:
    url_column: str
    media_column: str
    title_column: str


@dataclass
class WarningRecord:
    warning_type: str
    workbook_side: str
    sheet_name: str
    row_number: Optional[int]
    details: str

    def to_dict(self) -> Dict[str, Any]:
        return {
            "warning_type": self.warning_type,
            "workbook_side": self.workbook_side,
            "sheet_name": self.sheet_name,
            "row_number": self.row_number,
            "details": self.details,
        }


@dataclass
class RowRecord:
    sheet_name: str
    source_row_number: int
    row_source: str
    key_type: str
    compare_key: str
    data: Dict[str, Any]


@dataclass
class ParsedSheet:
    name: str
    columns: List[str]
    rows_in_order: List[RowRecord] = field(default_factory=list)
    rows_by_key: Dict[str, List[RowRecord]] = field(default_factory=dict)


@dataclass
class WorkbookData:
    sheet_names: List[str]
    sheets: Dict[str, Any]


@dataclass
class InconsistentKeyInfo:
    removed_sheets: Set[str]
    remaining_sheets: Set[str]


@dataclass
class OutputRow:
    sheet_name: str
    data: Dict[str, Any]
    diff_status: str
    key_type: str
    compare_key: str
    row_source: str
    source_row_number: int


@dataclass
class ComparisonSummary:
    old_sheet_count: int
    new_sheet_count: int
    common_sheet_count: int
    old_only_sheet_count: int
    new_only_sheet_count: int
    added_count: int
    removed_count: int
    inconsistent_removal_count: int
    warnings_count: int


@dataclass
class ComparisonResult:
    summary: ComparisonSummary
    warnings: List[WarningRecord]
    sheet_rows: Dict[str, List[OutputRow]]
    sheet_column_order: Dict[str, List[str]]
    required_empty_sheets: Set[str]
    sheet_order: List[str]
