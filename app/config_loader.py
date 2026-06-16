import json
import sys
from pathlib import Path
from typing import Any, Dict, List, Tuple

from .default_configs import DEFAULT_RANGE_CONFIG, DEFAULT_TEMPLATE_FILL_CONFIG
from .exceptions import ConfigError
from .models import BlockSpec, SheetSpec, SourceWorkbookSpec
from .utils import get_runtime_base_dir, parse_range

try:
    import yaml  # type: ignore
except Exception:
    yaml = None


def _read_config(path: Path) -> Dict[str, Any]:
    suffix = path.suffix.lower()
    try:
        content = path.read_text(encoding="utf-8")
    except OSError as exc:
        raise ConfigError("Не удалось прочитать конфиг: {0}".format(exc)) from exc

    if suffix == ".json":
        try:
            data = json.loads(content)
        except Exception as exc:
            raise ConfigError("Ошибка чтения JSON-конфига: {0}".format(exc)) from exc
        if not isinstance(data, dict):
            raise ConfigError("JSON-конфиг должен содержать объект верхнего уровня.")
        return data

    if suffix in (".yaml", ".yml"):
        if yaml is None:
            raise ConfigError("Найден YAML-конфиг, но библиотека PyYAML не установлена.")
        try:
            data = yaml.safe_load(content)
        except Exception as exc:
            raise ConfigError("Ошибка чтения YAML-конфига: {0}".format(exc)) from exc
        if not isinstance(data, dict):
            raise ConfigError("YAML-конфиг должен содержать объект верхнего уровня.")
        return data

    raise ConfigError("Неподдерживаемый формат конфигурации: {0}".format(path))


def _config_paths_for_base(base_dir: Path, config_name: str) -> List[Path]:
    config_dir = base_dir / "config"
    return [
        config_dir / (config_name + ".yaml"),
        config_dir / (config_name + ".yml"),
        config_dir / (config_name + ".json"),
    ]


def _candidate_paths(config_name: str) -> List[Path]:
    candidates = []
    if getattr(sys, "_MEIPASS", None):
        candidates.extend(_config_paths_for_base(Path(getattr(sys, "_MEIPASS")), config_name))
    candidates.extend(_config_paths_for_base(get_runtime_base_dir(), config_name))
    candidates.extend(_config_paths_for_base(Path.cwd(), config_name))
    candidates.extend(_config_paths_for_base(Path(__file__).resolve().parent.parent, config_name))

    unique = []
    seen = set()
    for item in candidates:
        key = str(item)
        if key not in seen:
            seen.add(key)
            unique.append(item)
    return unique


class RangeConfigLoader:
    def __init__(self, explicit_path: str = None):
        self.explicit_path = explicit_path

    def load(self) -> Dict[str, Any]:
        config_path, raw = self._resolve_config_data()
        self._validate_top_level(raw)
        return {
            "path": config_path,
            "data_sheet_name": raw.get("data_sheet_name", "Данные"),
            "report_sheet_name": raw.get("report_sheet_name", "Отчет"),
            "headers": raw.get("headers", ["Номер счетчика", "T1", "T2", "T3"]),
            "technical_notes": raw.get("technical_notes", []),
            "source_workbooks": self._build_sources(raw["source_workbooks"]),
        }

    def _resolve_config_data(self) -> Tuple[str, Dict[str, Any]]:
        if self.explicit_path:
            path = Path(self.explicit_path)
            if not path.exists():
                raise ConfigError("Файл конфигурации не найден: {0}".format(path))
            return str(path), _read_config(path)

        for candidate in _candidate_paths("ranges"):
            if candidate.exists():
                return str(candidate), _read_config(candidate)

        return "[встроенный конфиг]", dict(DEFAULT_RANGE_CONFIG)

    def _validate_top_level(self, raw: Dict[str, Any]) -> None:
        if not isinstance(raw, dict):
            raise ConfigError("Конфигурация должна быть объектом.")
        if "source_workbooks" not in raw:
            raise ConfigError("В конфигурации отсутствует ключ 'source_workbooks'.")
        headers = raw.get("headers", [])
        if not isinstance(headers, list) or len(headers) != 4:
            raise ConfigError("Ключ 'headers' должен содержать список из 4 заголовков.")

    def _build_sources(self, items: List[Dict[str, Any]]) -> List[SourceWorkbookSpec]:
        if not isinstance(items, list) or not items:
            raise ConfigError("Список 'source_workbooks' пуст или имеет неверный формат.")

        result = []
        for source_item in items:
            key = source_item.get("key")
            display_name = source_item.get("display_name")
            sheets = source_item.get("sheets")
            if not key or not display_name or not isinstance(sheets, list) or not sheets:
                raise ConfigError("Некорректное описание source_workbooks.")
            result.append(
                SourceWorkbookSpec(
                    key=key,
                    display_name=display_name,
                    sheets=self._build_sheets(sheets),
                )
            )
        return result

    def _build_sheets(self, items: List[Dict[str, Any]]) -> List[SheetSpec]:
        result = []
        for sheet_item in items:
            name = sheet_item.get("name")
            blocks = sheet_item.get("blocks")
            if not name or not isinstance(blocks, list) or not blocks:
                raise ConfigError("Некорректное описание листа в конфигурации.")
            result.append(SheetSpec(name=name, blocks=self._build_blocks(blocks)))
        return result

    def _build_blocks(self, items: List[Dict[str, Any]]) -> List[BlockSpec]:
        result = []
        for block_item in items:
            name = block_item.get("name")
            meter_range = block_item.get("meter_range")
            if not name or not meter_range:
                raise ConfigError("Каждый блок должен содержать name и meter_range.")
            result.append(
                BlockSpec(
                    name=name,
                    meter_range=parse_range(meter_range),
                    t1_range=parse_range(block_item["t1_range"]) if block_item.get("t1_range") else None,
                    t2_range=parse_range(block_item["t2_range"]) if block_item.get("t2_range") else None,
                    t3_range=parse_range(block_item["t3_range"]) if block_item.get("t3_range") else None,
                )
            )
        return result


class TemplateFillConfigLoader:
    def __init__(self, explicit_path: str = None):
        self.explicit_path = explicit_path

    def load(self) -> Dict[str, Any]:
        config_path, raw = self._resolve_config_data()
        if not isinstance(raw, dict):
            raise ConfigError("Конфигурация заполнения шаблона должна быть объектом.")
        config = dict(DEFAULT_TEMPLATE_FILL_CONFIG)
        config.update(raw)
        config["path"] = config_path
        config["source_headers"] = dict(DEFAULT_TEMPLATE_FILL_CONFIG["source_headers"], **raw.get("source_headers", {}))
        config["template_search"] = dict(DEFAULT_TEMPLATE_FILL_CONFIG["template_search"], **raw.get("template_search", {}))
        config["template_headers"] = dict(DEFAULT_TEMPLATE_FILL_CONFIG["template_headers"], **raw.get("template_headers", {}))
        config["tariff_labels"] = dict(DEFAULT_TEMPLATE_FILL_CONFIG["tariff_labels"], **raw.get("tariff_labels", {}))
        return config

    def _resolve_config_data(self) -> Tuple[str, Dict[str, Any]]:
        if self.explicit_path:
            path = Path(self.explicit_path)
            if not path.exists():
                raise ConfigError("Файл конфигурации не найден: {0}".format(path))
            return str(path), _read_config(path)

        for candidate in _candidate_paths("template_fill"):
            if candidate.exists():
                return str(candidate), _read_config(candidate)

        return "[встроенный конфиг]", dict(DEFAULT_TEMPLATE_FILL_CONFIG)
