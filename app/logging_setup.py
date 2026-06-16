import logging
from logging.handlers import RotatingFileHandler

from .utils import ensure_directory, get_runtime_base_dir


def configure_logging():
    base_dir = get_runtime_base_dir()
    logs_dir = base_dir / "logs"
    ensure_directory(logs_dir)

    log_path = logs_dir / "meter_filler.log"
    logger = logging.getLogger()
    if logger.handlers:
        return

    logger.setLevel(logging.INFO)

    formatter = logging.Formatter(
        "%(asctime)s | %(levelname)s | %(name)s | %(message)s"
    )

    file_handler = RotatingFileHandler(
        str(log_path),
        maxBytes=1024 * 1024,
        backupCount=3,
        encoding="utf-8",
    )
    file_handler.setFormatter(formatter)
    logger.addHandler(file_handler)
