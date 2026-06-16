import logging
from collections import Counter
from io import BytesIO
from typing import Dict, List, Tuple

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .config_loader import RangeConfigLoader
from .exceptions import SaveError, ValidationError
from .models import BlockSpec, ExtractedRow, IssueRecord, ProcessingResult, SourceWorkbookSpec
from .utils import (
    is_excel_error,
    make_report_path,
    normalize_cell_value,
    normalize_duplicate_key,
    normalize_meter_for_display,
    range_lengths_match,
    timestamp_text,
)

LOGGER = logging.getLogger(__name__)


class ReadingsCollectorProcessor:
    def __init__(self, config_path: str = None):
        loader = RangeConfigLoader(config_path)
        config_data = loader.load()
        self.config_path = config_data["path"]
        self.data_sheet_name = config_data["data_sheet_name"]
        self.report_sheet_name = config_data["report_sheet_name"]
        self.headers = config_data["headers"]
        self.technical_notes = config_data["technical_notes"]
        self.source_specs = config_data["source_workbooks"]

    def process(self, source_file_map: Dict[str, str]) -> ProcessingResult:
        self._validate_input_paths(source_file_map)
        source_workbooks = {}
        for source_spec in self.source_specs:
            source_workbooks[source_spec.key] = self._load_workbook(source_file_map[source_spec.key], data_only=True)

        extracted_rows, issues = self._extract_all(source_workbooks)
        self._add_duplicate_issues(extracted_rows, issues)
        workbook = self._build_result_workbook(extracted_rows, issues)

        duplicate_keys = self._duplicate_keys(extracted_rows)
        stats = {
            "data_rows": len(extracted_rows),
            "issue_count": len(issues),
            "duplicate_count": len(duplicate_keys),
            "duplicate_row_count": len([item for item in issues if item.issue_type == "Дубликат"]),
            "block_count": len(set([row.source_title for row in extracted_rows])),
        }
        report_text = self._build_report_text(issues, stats)
        return ProcessingResult(workbook=workbook, report_text=report_text, data_rows=extracted_rows, issues=issues, stats=stats)

    def save(self, result: ProcessingResult, output_path: str) -> Tuple[str, str]:
        try:
            result.workbook.save(output_path)
        except PermissionError as exc:
            raise SaveError("Не удалось сохранить файл. Возможно, итоговый Excel уже открыт в другой программе.") from exc
        except OSError as exc:
            raise SaveError("Ошибка сохранения итогового файла: {0}".format(exc)) from exc

        report_path = make_report_path(output_path)
        try:
            with open(report_path, "w", encoding="utf-8") as report_file:
                report_file.write(result.report_text)
        except OSError as exc:
            raise SaveError("Файл Excel сохранен, но текстовый отчет сохранить не удалось: {0}".format(exc)) from exc
        return output_path, report_path

    def workbook_to_bytes(self, result: ProcessingResult) -> bytes:
        buffer = BytesIO()
        result.workbook.save(buffer)
        return buffer.getvalue()

    def _validate_input_paths(self, source_file_map: Dict[str, str]) -> None:
        for source_spec in self.source_specs:
            path = source_file_map.get(source_spec.key)
            if not path:
                raise ValidationError("Не выбран файл: {0}".format(source_spec.display_name))
            if not path.lower().endswith(".xlsx"):
                raise ValidationError("Файл '{0}' должен иметь формат .xlsx".format(source_spec.display_name))

    def _load_workbook(self, path: str, data_only: bool):
        try:
            return load_workbook(path, data_only=data_only)
        except FileNotFoundError as exc:
            raise ValidationError("Файл не найден: {0}".format(path)) from exc
        except PermissionError as exc:
            raise ValidationError("Нет доступа к файлу: {0}".format(path)) from exc
        except Exception as exc:
            raise ValidationError("Не удалось открыть Excel-файл: {0}. Ошибка: {1}".format(path, exc)) from exc

    def _extract_all(self, source_workbooks) -> Tuple[List[ExtractedRow], List[IssueRecord]]:
        extracted_rows = []
        issues = []
        for source_spec in self.source_specs:
            workbook = source_workbooks[source_spec.key]
            for sheet_spec in source_spec.sheets:
                if sheet_spec.name not in workbook.sheetnames:
                    raise ValidationError("В файле '{0}' отсутствует лист '{1}'.".format(source_spec.display_name, sheet_spec.name))
                worksheet = workbook[sheet_spec.name]
                for block in sheet_spec.blocks:
                    self._validate_block_ranges(source_spec, sheet_spec.name, block, worksheet.max_row)
                    block_rows, block_issues = self._extract_block(source_spec, sheet_spec.name, block, worksheet)
                    extracted_rows.extend(block_rows)
                    issues.extend(block_issues)
        return extracted_rows, issues

    def _validate_block_ranges(self, source_spec: SourceWorkbookSpec, sheet_name: str, block: BlockSpec, worksheet_max_row: int) -> None:
        block_ranges = [block.meter_range, block.t1_range, block.t2_range, block.t3_range]
        if not range_lengths_match(block_ranges):
            raise ValidationError("Несовпадение длины диапазонов: файл '{0}', лист '{1}', блок '{2}'.".format(source_spec.display_name, sheet_name, block.name))
        for current_range in [item for item in block_ranges if item is not None]:
            if current_range.end_row > worksheet_max_row:
                raise ValidationError("Диапазон {0} выходит за пределы листа '{1}' в файле '{2}'.".format(current_range.as_text, sheet_name, source_spec.display_name))

    def _extract_block(self, source_spec, sheet_name: str, block: BlockSpec, worksheet):
        rows = []
        issues = []
        source_title = "Источник: {0} / {1}".format(sheet_name, block.name)
        length = block.meter_range.length
        for offset in range(length):
            excel_row_number = block.meter_range.start_row + offset
            meter_value = normalize_meter_for_display(self._read_value(worksheet, block.meter_range.column, excel_row_number))
            t1_value = self._read_value_optional(worksheet, block.t1_range, offset)
            t2_value = self._read_value_optional(worksheet, block.t2_range, offset)
            t3_value = self._read_value_optional(worksheet, block.t3_range, offset)
            row = ExtractedRow(
                source_file=source_spec.display_name,
                sheet_name=sheet_name,
                block_name=block.name,
                source_title=source_title,
                block_row_index=offset + 1,
                excel_row_number=excel_row_number,
                meter_number=meter_value,
                t1=t1_value,
                t2=t2_value,
                t3=t3_value,
                issues=[],
            )
            row_issues = self._build_row_issues(row)
            row.issues.extend(row_issues)
            rows.append(row)
            issues.extend(row_issues)
        return rows, issues

    def _build_row_issues(self, row: ExtractedRow) -> List[IssueRecord]:
        issues = []
        present_values = [row.meter_number, row.t1, row.t2, row.t3]
        if all(value is None for value in present_values):
            issues.append(self._make_issue(row, "Пустая строка", "Полностью пустая строка перенесена без изменений"))
            return issues

        missing_fields = []
        if row.meter_number is None:
            missing_fields.append("Номер счетчика")
        if row.t1 is None:
            missing_fields.append("T1")
        if row.t2 is None:
            missing_fields.append("T2")
        if missing_fields:
            issues.append(self._make_issue(row, "Неполная строка", "Есть пустые поля ({0}), строка перенесена как есть".format(", ".join(missing_fields))))
        if row.meter_number is None and any(value is not None for value in [row.t1, row.t2, row.t3]):
            issues.append(self._make_issue(row, "Пустой номер счетчика", "Отсутствует номер счетчика при наличии показаний, строка перенесена как есть"))
        for name, value in [("T1", row.t1), ("T2", row.t2), ("T3", row.t3)]:
            if is_excel_error(value):
                issues.append(self._make_issue(row, "Ошибка Excel", "В поле {0} обнаружено значение ошибки Excel: {1}".format(name, value)))
        return issues

    def _make_issue(self, row: ExtractedRow, issue_type: str, issue_text: str) -> IssueRecord:
        return IssueRecord(
            source_file=row.source_file,
            sheet_name=row.sheet_name,
            block_name=row.block_name,
            source_title=row.source_title,
            block_row_index=row.block_row_index,
            excel_row_number=row.excel_row_number,
            issue_type=issue_type,
            issue_text=issue_text,
            meter_number=row.meter_number,
            t1=row.t1,
            t2=row.t2,
            t3=row.t3,
        )

    def _read_value(self, worksheet, column: str, row: int):
        return normalize_cell_value(worksheet["{0}{1}".format(column, row)].value)

    def _read_value_optional(self, worksheet, range_spec, offset: int):
        if range_spec is None:
            return None
        row = range_spec.start_row + offset
        return self._read_value(worksheet, range_spec.column, row)

    def _add_duplicate_issues(self, rows: List[ExtractedRow], issues: List[IssueRecord]) -> None:
        counter = Counter([normalize_duplicate_key(row.meter_number) for row in rows if normalize_duplicate_key(row.meter_number)])
        for row in rows:
            duplicate_key = normalize_duplicate_key(row.meter_number)
            if duplicate_key and counter[duplicate_key] > 1:
                issue = self._make_issue(row, "Дубликат", "Обнаружен дубликат номера счетчика: {0}".format(row.meter_number))
                row.issues.append(issue)
                issues.append(issue)

    def _duplicate_keys(self, rows: List[ExtractedRow]):
        counter = Counter([normalize_duplicate_key(row.meter_number) for row in rows if normalize_duplicate_key(row.meter_number)])
        return [key for key, count in counter.items() if count > 1]

    def _build_result_workbook(self, rows: List[ExtractedRow], issues: List[IssueRecord]):
        workbook = Workbook()
        data_sheet = workbook.active
        data_sheet.title = self.data_sheet_name
        report_sheet = workbook.create_sheet(self.report_sheet_name)
        self._write_data_sheet(data_sheet, rows)
        self._write_report_sheet(report_sheet, rows, issues)
        return workbook

    def _write_data_sheet(self, sheet, rows: List[ExtractedRow]) -> None:
        for column_index, header in enumerate(self.headers, start=1):
            cell = sheet.cell(row=1, column=column_index, value=header)
            cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            cell.fill = PatternFill(fill_type="solid", fgColor="1F4E78")
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = self._thin_border()
        current_row = 2
        current_group = None
        for index, row in enumerate(rows):
            if row.source_title != current_group:
                self._write_separator_row(sheet, current_row, row.source_title)
                current_row += 1
                current_group = row.source_title
            values = [row.meter_number, row.t1, row.t2, row.t3]
            for column_index, value in enumerate(values, start=1):
                cell = sheet.cell(row=current_row, column=column_index, value=value)
                cell.border = self._thin_border()
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if column_index == 1:
                    cell.number_format = "@"
                if row.issues:
                    cell.fill = PatternFill(fill_type="solid", fgColor="FFF2CC")
            current_row += 1
            next_index = index + 1
            if next_index < len(rows) and rows[next_index].source_title != current_group:
                current_row += 1
        self._set_data_sheet_layout(sheet)

    def _write_separator_row(self, sheet, row_index: int, title: str) -> None:
        for column_index in range(1, 5):
            cell = sheet.cell(row=row_index, column=column_index)
            if column_index == 1:
                cell.value = title
            cell.font = Font(name="Calibri", size=11, bold=True)
            cell.fill = PatternFill(fill_type="solid", fgColor="D9E2F3")
            cell.alignment = Alignment(horizontal="left", vertical="center")
            cell.border = self._thin_border()

    def _write_report_sheet(self, sheet, rows: List[ExtractedRow], issues: List[IssueRecord]) -> None:
        summary = [
            ("Дата и время обработки", timestamp_text()),
            ("Конфигурация", self.config_path),
            ("Всего строк данных", len(rows)),
            ("Всего проблемных записей", len(issues)),
            ("Уникальных дубликатов счетчиков", len(self._duplicate_keys(rows))),
            ("Строк с дубликатами счетчиков", len([item for item in issues if item.issue_type == "Дубликат"])),
        ]
        sheet["A1"] = "Отчет по обработке"
        sheet["A1"].font = Font(name="Calibri", size=14, bold=True)
        sheet["A1"].fill = PatternFill(fill_type="solid", fgColor="D9EAD3")
        current_row = 3
        for left, right in summary:
            sheet.cell(row=current_row, column=1, value=left).font = Font(bold=True)
            sheet.cell(row=current_row, column=2, value=right)
            current_row += 1
        current_row += 1
        sheet.cell(row=current_row, column=1, value="Технические примечания").font = Font(bold=True)
        current_row += 1
        for note in self.technical_notes:
            sheet.cell(row=current_row, column=1, value=note)
            current_row += 1
        current_row += 1
        headers = ["Источник", "Лист", "Блок", "№ строки в блоке", "№ строки Excel", "Тип проблемы", "Описание", "Номер счетчика", "T1", "T2", "T3"]
        for column_index, header in enumerate(headers, start=1):
            cell = sheet.cell(row=current_row, column=column_index, value=header)
            cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            cell.fill = PatternFill(fill_type="solid", fgColor="7F6000")
            cell.border = self._thin_border()
            cell.alignment = Alignment(horizontal="center", vertical="center")
        issue_header_row = current_row
        current_row += 1
        for issue in issues:
            values = [issue.source_file, issue.sheet_name, issue.block_name, issue.block_row_index, issue.excel_row_number, issue.issue_type, issue.issue_text, issue.meter_number, issue.t1, issue.t2, issue.t3]
            for column_index, value in enumerate(values, start=1):
                cell = sheet.cell(row=current_row, column=column_index, value=value)
                cell.border = self._thin_border()
                cell.alignment = Alignment(vertical="top")
            current_row += 1
        sheet.freeze_panes = "A{0}".format(issue_header_row + 1)
        self._set_report_sheet_layout(sheet)

    def _set_data_sheet_layout(self, sheet) -> None:
        widths = {1: 28, 2: 16, 3: 16, 4: 16}
        for column_index, width in widths.items():
            sheet.column_dimensions[get_column_letter(column_index)].width = width
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = "A1:D1"

    def _set_report_sheet_layout(self, sheet) -> None:
        widths = {1: 34, 2: 18, 3: 16, 4: 16, 5: 16, 6: 18, 7: 55, 8: 24, 9: 16, 10: 16, 11: 16}
        for column_index, width in widths.items():
            sheet.column_dimensions[get_column_letter(column_index)].width = width

    def _thin_border(self) -> Border:
        side = Side(style="thin", color="808080")
        return Border(left=side, right=side, top=side, bottom=side)

    def _build_report_text(self, issues: List[IssueRecord], stats: Dict[str, int]) -> str:
        lines = []
        lines.append("ОТЧЕТ ПО ОБРАБОТКЕ")
        lines.append("Дата и время: {0}".format(timestamp_text()))
        lines.append("Конфигурация: {0}".format(self.config_path))
        lines.append("")
        lines.append("Технические примечания:")
        for note in self.technical_notes:
            lines.append("- {0}".format(note))
        lines.append("")
        lines.append("Статистика:")
        lines.append("- Всего строк данных: {0}".format(stats["data_rows"]))
        lines.append("- Всего проблемных записей: {0}".format(stats["issue_count"]))
        lines.append("- Уникальных дубликатов счетчиков: {0}".format(stats["duplicate_count"]))
        lines.append("- Строк с дубликатами счетчиков: {0}".format(stats["duplicate_row_count"]))
        lines.append("- Всего блоков: {0}".format(stats["block_count"]))
        lines.append("")
        if issues:
            lines.append("Проблемные строки:")
            for index, issue in enumerate(issues, start=1):
                lines.append("{0}. {1} | {2} | {3} | строка блока {4} / Excel {5} | {6} | {7}".format(index, issue.source_file, issue.sheet_name, issue.block_name, issue.block_row_index, issue.excel_row_number, issue.issue_type, issue.issue_text))
        else:
            lines.append("Проблемных строк не обнаружено.")
        return "\n".join(lines)
