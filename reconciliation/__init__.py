"""Reconciliation engine - core matching logic."""

from collections import defaultdict, deque
from datetime import date, timedelta
from decimal import Decimal
from typing import Optional

from config import config
from domain import (
    AccountingRecord,
    BankMovement,
    ReconciledItem,
    UnmatchedAccountingRecord,
    UnmatchedBankMovement,
    ReconciliationResult,
)


def reconciliation_key(fecha: date, valor: Decimal) -> tuple[date, Decimal]:
    """Create a normalized reconciliation key."""
    return (fecha, valor.quantize(config.RECONCILIATION_QUANTIZE))


class ReconciliationEngine:
    """Performs bank-to-accounting reconciliation."""

    def __init__(self, date_tolerance_days: int = 3):
        """
        Initialize reconciliation engine.

        Args:
            date_tolerance_days: Number of days tolerance for date matching (±days)
        """
        self.date_tolerance_days = date_tolerance_days

    def reconcile(
        self,
        movimientos_banco: list[BankMovement],
        registros_contables: list[AccountingRecord],
    ) -> ReconciliationResult:
        """
        Match bank movements to accounting records.

        Matching rule: date within tolerance and signed amount.
        - Bank positive (income) matches accounting débito
        - Bank negative (expense) matches accounting crédito
        - Each accounting record used at most once
        """
        # Index accounting records by reconciliation key
        indices_contables: defaultdict[tuple[date, Decimal], deque[int]] = defaultdict(deque)

        for idx, registro in enumerate(registros_contables):
            valor = registro.valor_firmado
            if valor != 0:
                clave = reconciliation_key(registro.fecha, valor)
                indices_contables[clave].append(idx)

        conciliados = []
        pendientes_banco = []
        indices_usados = set()

        # Match bank movements
        for movimiento in movimientos_banco:
            matched = False

            # Try exact date match first
            clave_exacta = reconciliation_key(movimiento.fecha, movimiento.valor)
            cola = indices_contables.get(clave_exacta)

            if cola:
                idx = cola.popleft()
                indices_usados.add(idx)
                registro = registros_contables[idx]
                conciliados.append(self._crear_conciliado(movimiento, registro))
                matched = True
            else:
                # Try with date tolerance
                for days_offset in range(-self.date_tolerance_days, self.date_tolerance_days + 1):
                    if days_offset == 0:
                        continue  # Already tried exact
                    fecha_ajustada = movimiento.fecha + timedelta(days=days_offset)
                    clave_tolerancia = reconciliation_key(fecha_ajustada, movimiento.valor)
                    cola_tol = indices_contables.get(clave_tolerancia)
                    if cola_tol:
                        idx = cola_tol.popleft()
                        indices_usados.add(idx)
                        registro = registros_contables[idx]
                        conciliados.append(self._crear_conciliado(movimiento, registro))
                        matched = True
                        break

            if not matched:
                pendientes_banco.append(
                    UnmatchedBankMovement(
                        fecha=movimiento.fecha,
                        descripcion=movimiento.descripcion,
                        valor=movimiento.valor,
                        saldo=movimiento.saldo,
                        pagina=movimiento.pagina,
                    )
                )

        # Find unmatched accounting records
        pendientes_contables = []
        for idx, registro in enumerate(registros_contables):
            if idx in indices_usados:
                continue
            pendientes_contables.append(self._crear_pendiente_contable(registro))

        return ReconciliationResult(
            conciliados=conciliados,
            pendientes_banco=pendientes_banco,
            pendientes_contables=pendientes_contables,
            movimientos_banco_total=len(movimientos_banco),
            registros_contables_total=len(registros_contables),
            hojas_procesadas=[],  # Filled by service
            hojas_omitidas=[],  # Filled by service
        )

    def _crear_conciliado(self, mov: BankMovement, reg: AccountingRecord) -> ReconciledItem:
        """Create a reconciled item from matched pair."""
        return ReconciledItem(
            fecha_banco=mov.fecha,
            descripcion_banco=mov.descripcion,
            valor_banco=mov.valor,
            saldo_banco=mov.saldo,
            pagina_pdf=mov.pagina,
            hoja_excel=reg.hoja_excel,
            fila_excel=reg.fila_excel,
            cuenta=reg.cuenta,
            fecha_contable=reg.fecha,
            id_documento=reg.id_documento,
            nota=reg.nota,
            id_tercero=reg.id_tercero,
            debito=reg.debito,
            verificado=reg.verificado,
            credito=reg.credito,
        )

    def _crear_pendiente_contable(self, reg: AccountingRecord) -> UnmatchedAccountingRecord:
        """Create an unmatched accounting record."""
        return UnmatchedAccountingRecord(
            hoja_excel=reg.hoja_excel,
            fila_excel=reg.fila_excel,
            cuenta=reg.cuenta,
            fecha=reg.fecha,
            id_documento=reg.id_documento,
            nota=reg.nota,
            id_tercero=reg.id_tercero,
            debito=reg.debito,
            verificado=reg.verificado,
            credito=reg.credito,
        )