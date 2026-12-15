"""Centralized configuration for the bank reconciliation tool."""

import os
from decimal import Decimal
from pathlib import Path
import re


class Config:
    """Application configuration constants."""

    # File handling
    OUTPUT_DIR = Path(os.environ.get("OUTPUT_DIR", "resultados"))
    MAX_UPLOAD_MB = 30
    MAX_CONTENT_LENGTH = MAX_UPLOAD_MB * 1024 * 1024

    # Bank statement columns (PDF extraction output)
    BANK_COLUMNS = ["Fecha", "Descripción", "Valor", "Saldo", "Página"]

    # Accounting record columns (Excel input)
    ACCOUNTING_COLUMNS = [
        "Cuenta",
        "Fecha",
        "IdCuentaContableDocumento",
        "Nota",
        "IdTercero",
        "Débito",
        "Verificado",
        "Crédito",
    ]

    # PDF parsing regex - matches: DD/MM DESCRIPTION VALUE BALANCE
    MOVIMIENTO_REGEX = re.compile(
        r"^\s*(\d{1,2}/\d{1,2})\s+(.+?)\s+(-?[\d,]*\.\d{2})\s+([\d,]*\.\d{2})\s*$"
    )

    # Year detection regex in PDF
    YEAR_REGEX = re.compile(r"HASTA:\s*(\d{4})/\d{2}/\d{2}")

    # Decimal precision for monetary values
    DECIMAL_QUANTIZE = Decimal("0.01")

    # Excel output formatting
    FREEZE_PANE_CELL = "A2"
    MIN_COLUMN_WIDTH = 12
    MAX_COLUMN_WIDTH = 48

    # Reconciliation key precision
    RECONCILIATION_QUANTIZE = Decimal("0.01")

    # Date tolerance for reconciliation (days)
    DATE_TOLERANCE_DAYS = 3


config = Config()