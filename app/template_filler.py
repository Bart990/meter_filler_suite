import datetime
import logging
from collections import Counter
from io import BytesIO
from typing import Dict, List, Optional, Tuple

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .config_loader import TemplateFillConfigLoader
from .exceptions import SaveError, ValidationError
from .models import SourceDataRow, TemplateFillIssue, TemplateFillResult
from .utils import (
    make_report_path,
    normalize_cell_value,
    normalize_meter_for_match,
    normalize_tariff_label,
    sum_tariffs,
    timestamp_text,
)

LOGGER = logging.getLogger(__name__)


class TemplateFillerProcessor:
    def __init__(self, config_path: str = None):
        loader = TemplateFillConfigLoader(config_path)
        self.config = loader.load()
        self.config_path = self.config["path"]

    def process(self, template_path: str, collected_path: str) -> TemplateFillResult:
        self._validate_input_paths(template_path, collected_path)
        source_wb = self._load_workbook(collected_path, data_only=True)
        template_wb = self._load_workbook(template_path, data_only=False)
        source_rows = self._read_source_rows(source_wb)
        source_index = self._build_source_index(source_rows)
        duplicate_source_keys = set([key for key, items in source_index.items() if len(items) > 1])
        template_sheet, header_row, template_columns = self._find_template_sheet_and_columns(template_wb)

        issues = []
        stats = {
            "template_rows": 0,
            "matched_rows": 0,
            "filled_rows": 0,
            "not_found_rows": 0,
            "duplicate_source_rows": 0,
            "template_duplicate_rows": 0,
            "issue_count": 0,
        }
        template_duplicate_counter = self._template_duplicate_counter(template_sheet, header_row, template_columns["meter"])

        for row_number in range(header_row + 1, template_sheet.max_row + 1):
            meter_cell_value = normalize_cell_value(template_sheet.cell(row=row_number, column=template_columns["meter"]).value)
            tariff_cell_value = normalize_cell_value(template_sheet.cell(row=row_number, column=template_columns["tariff"]).value) if template_columns.get("tariff") else None
            if self._is_empty_template_row(template_sheet, row_number):
                continue
            meter_key = normalize_meter_for_match(meter_cell_value)
            stats["template_rows"] += 1
            if meter_key is None:
                issues.append(self._make_issue(template_sheet.title, row_number, "Пустой номер счетчика", "В шаблоне отсутствует номер счетчика.", meter_cell_value, tariff_cell_value, None))
                self._write_result_statuses(template_sheet, row_number, template_columns, "Пустой номер", "Пустой номер", "Пустой номер")
                continue
            if template_duplicate_counter.get(meter_key, 0) > 1:
                stats["template_duplicate_rows"] += 1
                issues.append(self._make_issue(template_sheet.title, row_number, "Дубликат в шаблоне", "Номер счетчика встречается в шаблоне более одного раза.", meter_cell_value, tariff_cell_value, None))
            source_candidates = source_index.get(meter_key, [])
            if not source_candidates:
                stats["not_found_rows"] += 1
                issues.append(self._make_issue(template_sheet.title, row_number, "Не найдено совпадение", "Счетчик не найден в файле общих показаний.", meter_cell_value, tariff_cell_value, None))
                self._write_result_statuses(template_sheet, row_number, template_columns, "Не найдено", "Не найдено", "Не найдено")
                continue
            if meter_key in duplicate_source_keys:
                stats["duplicate_source_rows"] += 1
                issues.append(self._make_issue(template_sheet.title, row_number, "Дубликат в источнике", "В файле общих показаний найдено несколько строк с таким номером счетчика.", meter_cell_value, tariff_cell_value, source_candidates[0]))
                self._write_result_statuses(template_sheet, row_number, template_columns, "Дубликат в источнике", "Дубликат в источнике", "Дубликат в источнике")
                continue

            source_row = source_candidates[0]
            stats["matched_rows"] += 1
            filled, row_issues = self._apply_fill_logic(template_sheet, row_number, template_columns, tariff_cell_value, source_row)
            if filled:
                stats["filled_rows"] += 1
            issues.extend(row_issues)

        self._write_report_sheet(template_wb, issues, stats)
        stats["issue_count"] = len(issues)
        report_text = self._build_report_text(issues, stats)
        return TemplateFillResult(workbook=template_wb, report_text=report_text, issues=issues, stats=stats)

    def save(self, result: TemplateFillResult, output_path: str) -> Tuple[str, str]:
        try:
            result.workbook.save(output_path)
        except PermissionError as exc:
            raise SaveError("Не удалось сохранить заполненный шаблон. Возможно, файл уже открыт.") from exc
        except OSError as exc:
            raise SaveError("Ошибка сохранения заполненного шаблона: {0}".format(exc)) from exc
        report_path = make_report_path(output_path)
        try:
            with open(report_path, "w", encoding="utf-8") as report_file:
                report_file.write(result.report_text)
        except OSError as exc:
            raise SaveError("Файл Excel сохранен, но текстовый отчет сохранить не удалось: {0}".format(exc)) from exc
        return output_path, report_path

    def workbook_to_bytes(self, result: TemplateFillResult) -> bytes:
        buffer = BytesIO()
        result.workbook.save(buffer)
        return buffer.getvalue()

    def _validate_input_paths(self, template_path: str, collected_path: str) -> None:
        if not template_path:
            raise ValidationError("Не выбран шаблон для заполнения.")
        if not template_path.lower().endswith(".xlsx"):
            raise ValidationError("Шаблон для заполнения должен иметь формат .xlsx")
        if not collected_path:
            raise ValidationError("Не выбран файл общих показаний.")
        if not collected_path.lower().endswith(".xlsx"):
            raise ValidationError("Файл общих показаний должен иметь формат .xlsx")

    def _load_workbook(self, path: str, data_only: bool):
        try:
            return load_workbook(path, data_only=data_only)
        except FileNotFoundError as exc:
            raise ValidationError("Файл не найден: {0}".format(path)) from exc
        except PermissionError as exc:
            raise ValidationError("Нет доступа к файлу: {0}".format(path)) from exc
        except Exception as exc:
            raise ValidationError("Не удалось открыть Excel-файл: {0}. Ошибка: {1}".format(path, exc)) from exc

    def _read_source_rows(self, workbook) -> List[SourceDataRow]:
        sheet_name = self.config.get("source_sheet_name", "Данные")
        if sheet_name not in workbook.sheetnames:
            raise ValidationError("В файле общих показаний отсутствует лист '{0}'.".format(sheet_name))
        sheet = workbook[sheet_name]
        header_map = self._header_map(sheet, 1)
        source_headers = self.config["source_headers"]
        try:
            meter_col = header_map[source_headers["meter"]]
            t1_col = header_map[source_headers["t1"]]
            t2_col = header_map[source_headers["t2"]]
            t3_col = header_map[source_headers["t3"]]
        except KeyError as exc:
            raise ValidationError("В файле общих показаний отсутствует обязательный заголовок: {0}".format(exc)) from exc
        rows = []
        for row_number in range(2, sheet.max_row + 1):
            meter_value = normalize_cell_value(sheet.cell(row=row_number, column=meter_col).value)
            if isinstance(meter_value, str) and meter_value.startswith("Источник:"):
                continue
            if meter_value is None and self._row_is_empty(sheet, row_number, max(t3_col, meter_col)):
                continue
            meter_key = normalize_meter_for_match(meter_value)
            if meter_key is None:
                continue
            rows.append(SourceDataRow(source_row_number=row_number, meter_number=meter_key, meter_key=meter_key, t1=normalize_cell_value(sheet.cell(row=row_number, column=t1_col).value), t2=normalize_cell_value(sheet.cell(row=row_number, column=t2_col).value), t3=normalize_cell_value(sheet.cell(row=row_number, column=t3_col).value)))
        return rows

    def _build_source_index(self, rows: List[SourceDataRow]) -> Dict[str, List[SourceDataRow]]:
        result = {}
        for row in rows:
            result.setdefault(row.meter_key, []).append(row)
        return result

    def _find_template_sheet_and_columns(self, workbook):
        search_cfg = self.config["template_search"]
        preferred_sheet_name = search_cfg.get("sheet_name")
        candidate_sheets = []
        if preferred_sheet_name and preferred_sheet_name in workbook.sheetnames:
            candidate_sheets.append(workbook[preferred_sheet_name])
        candidate_sheets.extend([workbook[name] for name in workbook.sheetnames if not preferred_sheet_name or name != preferred_sheet_name])
        max_rows = int(search_cfg.get("header_search_max_rows", 10))
        for sheet in candidate_sheets:
            for row_number in range(1, min(sheet.max_row, max_rows) + 1):
                header_map = self._normalized_header_map(sheet, row_number)
                columns = self._resolve_template_columns(header_map)
                if columns.get("meter") and columns.get("t1"):
                    return sheet, row_number, columns
        raise ValidationError("Не удалось определить структуру шаблона для заполнения. Проверьте заголовки.")

    def _resolve_template_columns(self, normalized_header_map):
        template_headers = self.config["template_headers"]
        result = {}
        for field_name, aliases in template_headers.items():
            result[field_name] = None
            for alias in aliases:
                normalized_alias = self._normalize_header(alias)
                if normalized_alias in normalized_header_map:
                    result[field_name] = normalized_header_map[normalized_alias]
                    break
        return result

    def _apply_fill_logic(self, sheet, row_number: int, columns: Dict[str, int], tariff_value, source_row: SourceDataRow):
        issues = []
        tariff_kind = self._tariff_kind(tariff_value)
        if tariff_kind == "single":
            value_t1 = sum_tariffs([source_row.t1, source_row.t2, source_row.t3])
            if value_t1 is None:
                issues.append(self._make_issue(sheet.title, row_number, "Нет данных", "Для однотарифного счетчика в файле общих показаний отсутствуют значения T1/T2/T3.", sheet.cell(row=row_number, column=columns["meter"]).value, tariff_value, source_row))
                self._write_result_statuses(sheet, row_number, columns, "Нет данных", "Не требуется", "Не требуется")
                return False, issues
            if columns.get("t1"):
                sheet.cell(row=row_number, column=columns["t1"], value=value_t1)
            if columns.get("t2"):
                sheet.cell(row=row_number, column=columns["t2"], value=None)
            if columns.get("t3"):
                sheet.cell(row=row_number, column=columns["t3"], value=None)
            self._write_result_statuses(sheet, row_number, columns, "Заполнено по сумме", "Не требуется", "Не требуется")
            if columns.get("date"):
                sheet.cell(row=row_number, column=columns["date"], value=datetime.date.today())
            return True, issues

        if tariff_kind == "double":
            filled = False
            if columns.get("t1"):
                sheet.cell(row=row_number, column=columns["t1"], value=source_row.t1)
                filled = filled or source_row.t1 is not None
            if columns.get("t2"):
                sheet.cell(row=row_number, column=columns["t2"], value=source_row.t2)
                filled = filled or source_row.t2 is not None
            if columns.get("t3"):
                sheet.cell(row=row_number, column=columns["t3"], value=None)
            self._write_result_statuses(sheet, row_number, columns, "Заполнено" if source_row.t1 is not None else "Нет значения", "Заполнено" if source_row.t2 is not None else "Нет значения", "Не требуется")
            if source_row.t1 is None:
                issues.append(self._make_issue(sheet.title, row_number, "Нет T1", "В файле общих показаний отсутствует T1.", sheet.cell(row=row_number, column=columns["meter"]).value, tariff_value, source_row))
            if source_row.t2 is None:
                issues.append(self._make_issue(sheet.title, row_number, "Нет T2", "В файле общих показаний отсутствует T2.", sheet.cell(row=row_number, column=columns["meter"]).value, tariff_value, source_row))
            if columns.get("date") and filled:
                sheet.cell(row=row_number, column=columns["date"], value=datetime.date.today())
            return filled, issues

        if tariff_kind == "triple":
            filled = False
            for col_key, source_value, issue_name in [("t1", source_row.t1, "Нет T1"), ("t2", source_row.t2, "Нет T2"), ("t3", source_row.t3, "Нет T3")]:
                col_index = columns.get(col_key)
                if col_index:
                    sheet.cell(row=row_number, column=col_index, value=source_value)
                    filled = filled or source_value is not None
                if source_value is None:
                    issues.append(self._make_issue(sheet.title, row_number, issue_name, "В файле общих показаний отсутствует {0}.".format(col_key.upper()), sheet.cell(row=row_number, column=columns["meter"]).value, tariff_value, source_row))
            self._write_result_statuses(sheet, row_number, columns, "Заполнено" if source_row.t1 is not None else "Нет значения", "Заполнено" if source_row.t2 is not None else "Нет значения", "Заполнено" if source_row.t3 is not None else "Нет значения")
            if columns.get("date") and filled:
                sheet.cell(row=row_number, column=columns["date"], value=datetime.date.today())
            return filled, issues

        issues.append(self._make_issue(sheet.title, row_number, "Неизвестная тарифность", "Не удалось определить тип тарифности. Применено прямое сопоставление T1/T2/T3.", sheet.cell(row=row_number, column=columns["meter"]).value, tariff_value, source_row))
        filled = False
        for col_key, source_value in [("t1", source_row.t1), ("t2", source_row.t2), ("t3", source_row.t3)]:
            col_index = columns.get(col_key)
            if col_index:
                sheet.cell(row=row_number, column=col_index, value=source_value)
                filled = filled or source_value is not None
        self._write_result_statuses(sheet, row_number, columns, "Заполнено" if source_row.t1 is not None else "Нет значения", "Заполнено" if source_row.t2 is not None else "Нет значения", "Заполнено" if source_row.t3 is not None else "Нет значения")
        if columns.get("date") and filled:
            sheet.cell(row=row_number, column=columns["date"], value=datetime.date.today())
        return filled, issues

    def _tariff_kind(self, tariff_value) -> str:
        normalized = normalize_tariff_label(tariff_value)
        tariff_labels = self.config["tariff_labels"]
        for kind, labels in tariff_labels.items():
            normalized_labels = [normalize_tariff_label(item) for item in labels]
            if normalized in normalized_labels:
                return kind
        return "unknown"

    def _template_duplicate_counter(self, sheet, header_row: int, meter_column: int):
        counter = Counter()
        for row_number in range(header_row + 1, sheet.max_row + 1):
            raw_value = normalize_cell_value(sheet.cell(row=row_number, column=meter_column).value)
            key = normalize_meter_for_match(raw_value)
            if key:
                counter[key] += 1
        return counter

    def _write_result_statuses(self, sheet, row_number: int, columns: Dict[str, int], status_t1: str, status_t2: str, status_t3: str) -> None:
        mapping = [("result_t1", status_t1), ("result_t2", status_t2), ("result_t3", status_t3)]
        for config_key, value in mapping:
            column_index = columns.get(config_key)
            if column_index:
                sheet.cell(row=row_number, column=column_index, value=value)

    def _write_report_sheet(self, workbook, issues: List[TemplateFillIssue], stats: Dict[str, int]) -> None:
        report_name = self.config.get("report_sheet_name", "Отчет заполнения")
        if report_name in workbook.sheetnames:
            workbook.remove(workbook[report_name])
        sheet = workbook.create_sheet(report_name)
        sheet["A1"] = "Отчет по заполнению шаблона"
        sheet["A1"].font = Font(name="Calibri", size=14, bold=True)
        sheet["A1"].fill = PatternFill(fill_type="solid", fgColor="D9EAD3")
        summary = [
            ("Дата и время", timestamp_text()),
            ("Конфигурация", self.config_path),
            ("Строк шаблона обработано", stats["template_rows"]),
            ("Совпадений найдено", stats["matched_rows"]),
            ("Строк фактически заполнено", stats["filled_rows"]),
            ("Не найдено в общих показаниях", stats["not_found_rows"]),
            ("Строк с дубликатами в общих показаниях", stats["duplicate_source_rows"]),
            ("Строк с дубликатами в шаблоне", stats["template_duplicate_rows"]),
            ("Всего замечаний", len(issues)),
        ]
        current_row = 3
        for left, right in summary:
            sheet.cell(row=current_row, column=1, value=left).font = Font(bold=True)
            sheet.cell(row=current_row, column=2, value=right)
            current_row += 1
        current_row += 1
        headers = ["Лист", "№ строки Excel", "Тип проблемы", "Описание", "Номер счетчика", "Тарифность", "Источник счетчика", "Источник T1", "Источник T2", "Источник T3"]
        for column_index, header in enumerate(headers, start=1):
            cell = sheet.cell(row=current_row, column=column_index, value=header)
            cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            cell.fill = PatternFill(fill_type="solid", fgColor="7F6000")
            cell.border = self._thin_border()
            cell.alignment = Alignment(horizontal="center", vertical="center")
        header_row = current_row
        current_row += 1
        for issue in issues:
            values = [issue.sheet_name, issue.excel_row_number, issue.issue_type, issue.issue_text, issue.meter_number, issue.tariff_type, issue.source_meter, issue.source_t1, issue.source_t2, issue.source_t3]
            for column_index, value in enumerate(values, start=1):
                cell = sheet.cell(row=current_row, column=column_index, value=value)
                cell.border = self._thin_border()
                cell.alignment = Alignment(vertical="top")
            current_row += 1
        widths = {1: 18, 2: 16, 3: 22, 4: 55, 5: 22, 6: 18, 7: 22, 8: 14, 9: 14, 10: 14}
        for column_index, width in widths.items():
            sheet.column_dimensions[get_column_letter(column_index)].width = width
        sheet.freeze_panes = "A{0}".format(header_row + 1)

    def _build_report_text(self, issues: List[TemplateFillIssue], stats: Dict[str, int]) -> str:
        lines = []
        lines.append("ОТЧЕТ ПО ЗАПОЛНЕНИЮ ШАБЛОНА")
        lines.append("Дата и время: {0}".format(timestamp_text()))
        lines.append("Конфигурация: {0}".format(self.config_path))
        lines.append("")
        lines.append("Статистика:")
        lines.append("- Строк шаблона обработано: {0}".format(stats["template_rows"]))
        lines.append("- Совпадений найдено: {0}".format(stats["matched_rows"]))
        lines.append("- Строк фактически заполнено: {0}".format(stats["filled_rows"]))
        lines.append("- Не найдено в общих показаниях: {0}".format(stats["not_found_rows"]))
        lines.append("- Строк с дубликатами в общих показаниях: {0}".format(stats["duplicate_source_rows"]))
        lines.append("- Строк с дубликатами в шаблоне: {0}".format(stats["template_duplicate_rows"]))
        lines.append("- Всего замечаний: {0}".format(len(issues)))
        lines.append("")
        if issues:
            lines.append("Замечания:")
            for index, issue in enumerate(issues, start=1):
                lines.append("{0}. {1} | Excel {2} | {3} | {4}".format(index, issue.sheet_name, issue.excel_row_number, issue.issue_type, issue.issue_text))
        else:
            lines.append("Замечаний нет.")
        return "\n".join(lines)

    def _header_map(self, sheet, row_number: int) -> Dict[str, int]:
        result = {}
        for column_index in range(1, sheet.max_column + 1):
            value = normalize_cell_value(sheet.cell(row=row_number, column=column_index).value)
            if value is not None:
                result[str(value)] = column_index
        return result

    def _normalized_header_map(self, sheet, row_number: int) -> Dict[str, int]:
        result = {}
        for column_index in range(1, sheet.max_column + 1):
            value = normalize_cell_value(sheet.cell(row=row_number, column=column_index).value)
            if value is not None:
                result[self._normalize_header(str(value))] = column_index
        return result

    def _normalize_header(self, text: str) -> str:
        return " ".join(text.strip().lower().replace("ё", "е").split())

    def _row_is_empty(self, sheet, row_number: int, max_column: int) -> bool:
        for column_index in range(1, max_column + 1):
            if normalize_cell_value(sheet.cell(row=row_number, column=column_index).value) is not None:
                return False
        return True

    def _is_empty_template_row(self, sheet, row_number: int) -> bool:
        return self._row_is_empty(sheet, row_number, min(sheet.max_column, 18))

    def _make_issue(self, sheet_name: str, row_number: int, issue_type: str, issue_text: str, meter_number, tariff_type, source_row: Optional[SourceDataRow]) -> TemplateFillIssue:
        return TemplateFillIssue(
            sheet_name=sheet_name,
            excel_row_number=row_number,
            issue_type=issue_type,
            issue_text=issue_text,
            meter_number=meter_number,
            tariff_type=tariff_type,
            source_meter=source_row.meter_number if source_row else None,
            source_t1=source_row.t1 if source_row else None,
            source_t2=source_row.t2 if source_row else None,
            source_t3=source_row.t3 if source_row else None,
        )

    def _thin_border(self) -> Border:
        side = Side(style="thin", color="808080")
        return Border(left=side, right=side, top=side, bottom=side)
