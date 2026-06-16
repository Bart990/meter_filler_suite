from pathlib import Path

from openpyxl import Workbook

from app.template_filler import TemplateFillerProcessor


def _make_collected_file(path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Данные"
    ws["A1"] = "Номер счетчика"
    ws["B1"] = "T1"
    ws["C1"] = "T2"
    ws["D1"] = "T3"
    ws["A2"] = "Источник: Test / B1"
    ws["A3"] = "27030553"
    ws["B3"] = 100
    ws["C3"] = 20
    ws["A4"] = "27030554"
    ws["B4"] = 300
    ws["C4"] = 50
    ws["D4"] = 10
    wb.save(path)


def _make_template_file(path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet0"
    headers = [
        "Адрес",
        "Квартира",
        "Номер ЛС",
        "Номер счетчика",
        "Марка счетчика",
        "Значность",
        "Тарифность ЛС",
        "Коэффициент трансформации",
        "Предыдущее показание T1",
        "Предыдущее показание T2",
        "Предыдущее показание T3",
        "Показание T1",
        "Показание T2",
        "Показание T3",
        "Дата показания",
        "Результат загрузки T1",
        "Результат загрузки T2",
        "Результат загрузки T3",
    ]
    for idx, header in enumerate(headers, start=1):
        ws.cell(row=1, column=idx, value=header)
    ws["D2"] = "27030553-16"
    ws["G2"] = "Однотарифный"
    ws["D3"] = "27030554"
    ws["G3"] = "Трехтарифный"
    ws["D4"] = "99999999"
    ws["G4"] = "Двухтарифный"
    wb.save(path)


def test_template_filler_matches_by_normalized_meter_and_fills_values(tmp_path):
    collected = tmp_path / "collected.xlsx"
    template = tmp_path / "template.xlsx"
    _make_collected_file(collected)
    _make_template_file(template)

    processor = TemplateFillerProcessor()
    result = processor.process(str(template), str(collected))
    ws = result.workbook["Sheet0"]

    assert ws["L2"].value == 120
    assert ws["M2"].value is None
    assert ws["P2"].value == "Заполнено по сумме"

    assert ws["L3"].value == 300
    assert ws["M3"].value == 50
    assert ws["N3"].value == 10

    assert ws["P4"].value == "Не найдено"
    assert result.stats["not_found_rows"] == 1
