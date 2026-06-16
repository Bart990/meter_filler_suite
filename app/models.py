from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional


@dataclass(frozen=True)
class RangeSpec:
    column: str
    start_row: int
    end_row: int

    @property
    def length(self) -> int:
        return self.end_row - self.start_row + 1

    @property
    def as_text(self) -> str:
        return "{0}{1}:{0}{2}".format(self.column, self.start_row, self.end_row)


@dataclass(frozen=True)
class BlockSpec:
    name: str
    meter_range: RangeSpec
    t1_range: Optional[RangeSpec] = None
    t2_range: Optional[RangeSpec] = None
    t3_range: Optional[RangeSpec] = None


@dataclass(frozen=True)
class SheetSpec:
    name: str
    blocks: List[BlockSpec]


@dataclass(frozen=True)
class SourceWorkbookSpec:
    key: str
    display_name: str
    sheets: List[SheetSpec]


@dataclass
class IssueRecord:
    source_file: str
    sheet_name: str
    block_name: str
    source_title: str
    block_row_index: int
    excel_row_number: int
    issue_type: str
    issue_text: str
    meter_number: Any
    t1: Any
    t2: Any
    t3: Any


@dataclass
class ExtractedRow:
    source_file: str
    sheet_name: str
    block_name: str
    source_title: str
    block_row_index: int
    excel_row_number: int
    meter_number: Any
    t1: Any
    t2: Any
    t3: Any
    issues: List[IssueRecord] = field(default_factory=list)


@dataclass
class ProcessingResult:
    workbook: Any
    report_text: str
    data_rows: List[ExtractedRow]
    issues: List[IssueRecord]
    stats: Dict[str, int]


@dataclass
class SourceDataRow:
    source_row_number: int
    meter_number: Any
    meter_key: str
    t1: Any
    t2: Any
    t3: Any


@dataclass
class TemplateFillIssue:
    sheet_name: str
    excel_row_number: int
    issue_type: str
    issue_text: str
    meter_number: Any
    tariff_type: Any
    source_meter: Any
    source_t1: Any
    source_t2: Any
    source_t3: Any


@dataclass
class TemplateFillResult:
    workbook: Any
    report_text: str
    issues: List[TemplateFillIssue]
    stats: Dict[str, int]
