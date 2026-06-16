class MeterFillerError(Exception):
    """Base application exception."""


class ValidationError(MeterFillerError):
    """Raised when application input is invalid."""


class ProcessingError(MeterFillerError):
    """Raised when workbook processing fails."""


class SaveError(MeterFillerError):
    """Raised when saving result workbook fails."""


class ConfigError(MeterFillerError):
    """Raised when configuration file is missing or invalid."""
