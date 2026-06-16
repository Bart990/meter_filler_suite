from pathlib import Path

from openpyxl import Workbook

from app.readings_collector import ReadingsCollectorProcessor


def _make_source_file(path: Path, sheet_name: str, meter_value, t1_value, t2_value):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws["D2"] = meter_value
    ws["I2"] = t1_value
    ws["J2"] = t2_value
    wb.save(path)


def test_collector_normalizes_meter_and_builds_result(tmp_path):
    source1 = tmp_path / "s1.xlsx"
    source2 = tmp_path / "s2.xlsx"
    _make_source_file(source1, "S1", "27030553-16", 100, 50)
    _make_source_file(source2, "S2", "0220282551431", 200, 25)

    config_path = tmp_path / "ranges.json"
    config_path.write_text(
        """
        {
          "headers": ["Номер счетчика", "T1", "T2", "T3"],
          "source_workbooks": [
            {
              "key": "source_1",
              "display_name": "A",
              "sheets": [{"name": "S1", "blocks": [{"name": "B1", "meter_range": "D2:D2", "t1_range": "I2:I2", "t2_range": "J2:J2"}]}]
            },
            {
              "key": "source_2",
              "display_name": "B",
              "sheets": [{"name": "S2", "blocks": [{"name": "B2", "meter_range": "D2:D2", "t1_range": "I2:I2", "t2_range": "J2:J2"}]}]
            }
          ]
        }
        """,
        encoding="utf-8",
    )

    processor = ReadingsCollectorProcessor(str(config_path))
    result = processor.process({"source_1": str(source1), "source_2": str(source2)})

    data_sheet = result.workbook["Данные"]
    assert data_sheet["A3"].value == "27030553"
    assert data_sheet["A6"].value == "220282551431"
