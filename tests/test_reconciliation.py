"""Unit tests for the reconciliation engine."""

from datetime import date
from decimal import Decimal

import pytest

from domain import BankMovement, AccountingRecord
from reconciliation import ReconciliationEngine


class TestReconciliationEngine:
    """Tests for the core matching logic."""

    def setup_method(self):
        self.engine = ReconciliationEngine()

    def _mov(self, day: int, value: str, desc: str = "Test") -> BankMovement:
        return BankMovement(
            fecha=date(2026, 1, day),
            descripcion=desc,
            valor=Decimal(value),
            saldo=Decimal("1000.00"),
            pagina=1,
        )

    def _reg(self, day: int, debito: str = "0", credito: str = "0", **kwargs) -> AccountingRecord:
        defaults = {
            "cuenta": "123",
            "fecha": date(2026, 1, day),
            "id_documento": "DOC-001",
            "nota": "Nota",
            "id_tercero": "TER-001",
            "debito": Decimal(debito),
            "verificado": "S",
            "credito": Decimal(credito),
            "hoja_excel": "Hoja1",
            "fila_excel": 2,
        }
        defaults.update(kwargs)
        return AccountingRecord(**defaults)

    def test_exact_match_positive_bank_to_debito(self):
        """Bank positive (income) matches accounting débito."""
        movimientos = [self._mov(15, "500.00")]
        registros = [self._reg(15, debito="500.00")]

        result = self.engine.reconcile(movimientos, registros)

        assert len(result.conciliados) == 1
        assert len(result.pendientes_banco) == 0
        assert len(result.pendientes_contables) == 0
        assert result.conciliados[0].valor_banco == Decimal("500.00")

    def test_exact_match_negative_bank_to_credito(self):
        """Bank negative (expense) matches accounting crédito."""
        movimientos = [self._mov(15, "-300.00")]
        registros = [self._reg(15, credito="300.00")]

        result = self.engine.reconcile(movimientos, registros)

        assert len(result.conciliados) == 1
        assert result.conciliados[0].valor_banco == Decimal("-300.00")

    def test_no_match_wrong_date(self):
        """Different dates outside tolerance window don't match."""
        # Use dates outside the 3-day tolerance window (15 vs 20 = 5 days apart)
        movimientos = [self._mov(15, "500.00")]
        registros = [self._reg(20, debito="500.00")]

        result = self.engine.reconcile(movimientos, registros)

        assert len(result.conciliados) == 0
        assert len(result.pendientes_banco) == 1
        assert len(result.pendientes_contables) == 1

    def test_no_match_wrong_amount(self):
        """Different amounts don't match."""
        movimientos = [self._mov(15, "500.00")]
        registros = [self._reg(15, debito="400.00")]

        result = self.engine.reconcile(movimientos, registros)

        assert len(result.conciliados) == 0
        assert len(result.pendientes_banco) == 1
        assert len(result.pendientes_contables) == 1

    def test_sign_mismatch_positive_bank_vs_credito(self):
        """Bank positive doesn't match accounting crédito."""
        movimientos = [self._mov(15, "500.00")]
        registros = [self._reg(15, credito="500.00")]

        result = self.engine.reconcile(movimientos, registros)

        assert len(result.conciliados) == 0
        assert len(result.pendientes_banco) == 1
        assert len(result.pendientes_contables) == 1

    def test_sign_mismatch_negative_bank_vs_debito(self):
        """Bank negative doesn't match accounting débito."""
        movimientos = [self._mov(15, "-500.00")]
        registros = [self._reg(15, debito="500.00")]

        result = self.engine.reconcile(movimientos, registros)

        assert len(result.conciliados) == 0
        assert len(result.pendientes_banco) == 1
        assert len(result.pendientes_contables) == 1

    def test_each_accounting_record_used_once(self):
        """Duplicate accounting records: each used at most once."""
        movimientos = [
            self._mov(15, "500.00"),
            self._mov(15, "500.00"),
        ]
        registros = [self._reg(15, debito="500.00")]  # Only one record

        result = self.engine.reconcile(movimientos, registros)

        assert len(result.conciliados) == 1
        assert len(result.pendientes_banco) == 1
        assert len(result.pendientes_contables) == 0

    def test_multiple_matches_same_day_different_amounts(self):
        """Multiple movements on same day with different amounts."""
        movimientos = [
            self._mov(15, "500.00"),
            self._mov(15, "300.00"),
        ]
        registros = [
            self._reg(15, debito="500.00"),
            self._reg(15, debito="300.00"),
        ]

        result = self.engine.reconcile(movimientos, registros)

        assert len(result.conciliados) == 2
        assert len(result.pendientes_banco) == 0
        assert len(result.pendientes_contables) == 0

    def test_zero_amount_not_indexed(self):
        """Accounting records with zero amount are not indexed for matching."""
        movimientos = [self._mov(15, "0.00")]
        registros = [self._reg(15, debito="0.00", credito="0.00")]

        result = self.engine.reconcile(movimientos, registros)

        # Zero amounts don't create index entries, so no match
        assert len(result.conciliados) == 0
        assert len(result.pendientes_banco) == 1
        assert len(result.pendientes_contables) == 1

    def test_unmatched_accounting_records_preserved(self):
        """Accounting records with no bank match appear in pendientes_contables."""
        movimientos = [self._mov(15, "500.00")]
        registros = [
            self._reg(15, debito="500.00"),
            self._reg(16, debito="300.00"),
        ]

        result = self.engine.reconcile(movimientos, registros)

        assert len(result.conciliados) == 1
        assert len(result.pendientes_banco) == 0
        assert len(result.pendientes_contables) == 1
        assert result.pendientes_contables[0].fecha == date(2026, 1, 16)

    def test_mixed_income_expense(self):
        """Mix of income (positive) and expense (negative) movements."""
        movimientos = [
            self._mov(15, "500.00"),   # Income
            self._mov(16, "-300.00"),  # Expense
        ]
        registros = [
            self._reg(15, debito="500.00"),
            self._reg(16, credito="300.00"),
        ]

        result = self.engine.reconcile(movimientos, registros)

        assert len(result.conciliados) == 2
        assert result.conciliados[0].valor_banco == Decimal("500.00")
        assert result.conciliados[1].valor_banco == Decimal("-300.00")

    def test_empty_inputs(self):
        """Empty inputs produce empty results."""
        result = self.engine.reconcile([], [])

        assert len(result.conciliados) == 0
        assert len(result.pendientes_banco) == 0
        assert len(result.pendientes_contables) == 0
        assert result.movimientos_banco_total == 0
        assert result.registros_contables_total == 0


if __name__ == "__main__":
    pytest.main([__file__, "-v"])