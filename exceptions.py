"""Typed exception hierarchy for the bank reconciliation tool."""


class FileCrossError(Exception):
    """Base exception for all application errors."""

    def __init__(self, message: str, *, original: Exception | None = None):
        super().__init__(message)
        self.original = original


class ParseError(FileCrossError):
    """Raised when a file cannot be parsed (PDF or Excel)."""

    pass


class ValidationError(FileCrossError):
    """Raised when input data fails validation (missing columns, invalid values)."""

    pass


class ReconciliationError(FileCrossError):
    """Raised when the reconciliation process fails."""

    pass


class OutputError(FileCrossError):
    """Raised when writing the output report fails."""

    pass


class ConfigurationError(FileCrossError):
    """Raised when configuration is invalid."""

    pass