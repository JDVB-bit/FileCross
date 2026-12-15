"""Domain models for the bank reconciliation tool."""

from dataclasses import dataclass
from datetime import date
from decimal import Decimal
from typing import Optional


@dataclass(slots=True)
class BankMovement:
    """A single movement extracted from a bank statement PDF."""

    fecha: date
    descripcion: str
    valor: Decimal
    saldo: Decimal
    pagina: int


@dataclass(slots=True)
class AccountingRecord:
    """A single accounting record from the Excel file."""

    cuenta: str
    fecha: date
    id_documento: str
    nota: str
    id_tercero: str
    debito: Decimal
    verificado: str
    credito: Decimal
    hoja_excel: str
    fila_excel: int

    @property
    def valor_firmado(self) -> Decimal:
        """Signed value: positive for débito, negative for crédito."""
        return self.debito if self.debito > 0 else -self.credito


@dataclass(slots=True)
class ReconciledItem:
    """A matched pair of bank movement and accounting record."""

    # Bank side
    fecha_banco: date
    descripcion_banco: str
    valor_banco: Decimal
    saldo_banco: Decimal
    pagina_pdf: int

    # Accounting side
    hoja_excel: str
    fila_excel: int
    cuenta: str
    fecha_contable: date
    id_documento: str
    nota: str
    id_tercero: str
    debito: Decimal
    verificado: str
    credito: Decimal


@dataclass(slots=True)
class UnmatchedBankMovement:
    """A bank movement with no matching accounting record."""

    fecha: date
    descripcion: str
    valor: Decimal
    saldo: Decimal
    pagina: int
    resultado: str = "No conciliado"
    motivo: str = "No se encontró un registro contable con la misma fecha y el mismo importe."


@dataclass(slots=True)
class UnmatchedAccountingRecord:
    """An accounting record with no matching bank movement."""

    hoja_excel: str
    fila_excel: int
    cuenta: str
    fecha: date
    id_documento: str
    nota: str
    id_tercero: str
    debito: Decimal
    verificado: str
    credito: Decimal
    resultado: str = "No conciliado"
    motivo: str = "No se encontró un movimiento bancario con la misma fecha y el mismo importe."


@dataclass(slots=True)
class ReconciliationResult:
    """Complete result of a reconciliation process."""

    conciliados: list[ReconciledItem]
    pendientes_banco: list[UnmatchedBankMovement]
    pendientes_contables: list[UnmatchedAccountingRecord]
    movimientos_banco_total: int
    registros_contables_total: int
    hojas_procesadas: list[dict]
    hojas_omitidas: list[str]

    @property
    def conciliados_count(self) -> int:
        return len(self.conciliados)

    @property
    def pendientes_banco_count(self) -> int:
        return len(self.pendientes_banco)

    @property
    def pendientes_contables_count(self) -> int:
        return len(self.pendientes_contables)


@dataclass(slots=True)
class ReconciliationSummary:
    """Summary data for the web template."""

    id: str
    movimientos_banco: int
    registros_contables: int
    pestanas_procesadas: int
    conciliados: int
    pendientes_banco: int
    pendientes_contables: int