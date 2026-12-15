"""Parser protocols and factory for the bank reconciliation tool."""

from abc import ABC, abstractmethod
from collections.abc import Sequence
from pathlib import Path

from domain import BankMovement, AccountingRecord


class BankParser(ABC):
    """Protocol for parsing bank statement files."""

    @abstractmethod
    def parse(self, file_path: Path) -> Sequence[BankMovement]:
        """Parse a bank statement file and return movements."""
        ...


class AccountingParser(ABC):
    """Protocol for parsing accounting record files."""

    @abstractmethod
    def parse(self, file_path: Path) -> tuple[Sequence[AccountingRecord], list[dict], list[str]]:
        """
        Parse an accounting file.

        Returns:
            Tuple of (records, sheets_read, sheets_skipped)
        """
        ...


def create_bank_parser() -> BankParser:
    """Factory function to create the default bank parser."""
    from parsers.pdf_parser import PdfBankParser

    return PdfBankParser()


def create_accounting_parser() -> AccountingParser:
    """Factory function to create the default accounting parser."""
    from parsers.excel_parser import ExcelAccountingParser

    return ExcelAccountingParser()