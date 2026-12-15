"""Unit tests for PDF and Excel parsers."""

from datetime import date
from decimal import Decimal
from pathlib import Path
import tempfile
import os

import pytest
from openpyxl import Workbook

from parsers.pdf_parser import PdfBankParser
from parsers.excel_parser import ExcelAccountingParser
from exceptions import ValidationError, ParseError


class TestPdfBankParser:
    """Tests for PDF parser - uses sample text since PDF generation is complex."""

    def setup_method(self):
        self.parser = PdfBankParser()

    def test_convertir_decimal_valid(self):
        assert self.parser._convertir_decimal("123.45") == Decimal("123.45")
        assert self.parser._convertir_decimal("-123.45") == Decimal("-123.45")
        assert self.parser._convertir_decimal("1,234.56") == Decimal("1234.56")
        assert self.parser._convertir_decimal("$1,234.56") == Decimal("1234.56")
        assert self.parser._convertir_decimal("0.00") == Decimal("0.00")

    def test_convertir_decimal_empty(self):
        assert self.parser._convertir_decimal("") == Decimal("0.00")
        assert self.parser._convertir_decimal(None) == Decimal("0.00")

    def test_convertir_decimal_invalid(self):
        with pytest.raises(ValueError):
            self.parser._convertir_decimal("invalid")

    def test_parsear_linea_valid(self):
        # Format: DD/MM DESCRIPTION VALUE BALANCE
        line = "15/01  PAGO NOMINA     -1500.00   5000.00"
        result = self.parser._parsear_linea(line, 2026, 1)

        assert result is not None
        assert result.fecha == date(2026, 1, 15)
        assert result.descripcion == "PAGO NOMINA"
        assert result.valor == Decimal("-1500.00")
        assert result.saldo == Decimal("5000.00")
        assert result.pagina == 1

    def test_parsear_linea_invalid_format(self):
        line = "INVALID LINE FORMAT"
        result = self.parser._parsear_linea(line, 2026, 1)
        assert result is None

    def test_parsear_linea_invalid_date(self):
        line = "32/01  TEST    -100.00   1000.00"
        result = self.parser._parsear_linea(line, 2026, 1)
        assert result is None

    def test_extraer_anio(self):
        text = "EXTRACTO HASTA: 2026/12/31 SALDO"
        anio = self.parser._extraer_anio(text)
        assert anio == 2026

    def test_extraer_anio_not_found(self):
        text = "NO YEAR HERE"
        anio = self.parser._extraer_anio(text)
        assert anio is None


class TestExcelAccountingParser:
    """Tests for Excel parser using real openpyxl workbooks."""

    def setup_method(self):
        self.parser = ExcelAccountingParser()

    def _create_test_excel(self, rows: list[dict], sheet_name: str = "Hoja1") -> Path:
        """Create a temporary Excel file with test data."""
        wb = Workbook()
        ws = wb.active
        ws.title = sheet_name

        # Headers
        headers = [
            "Cuenta", "Fecha", "IdCuentaContableDocumento", "Nota",
            "IdTercero", "Débito", "Verificado", "Crédito"
        ]
        ws.append(headers)

        for row in rows:
            ws.append([
                row.get("Cuenta", "123"),
                row.get("Fecha", "15/01/2026"),
                row.get("IdCuentaContableDocumento", "DOC-001"),
                row.get("Nota", "Test"),
                row.get("IdTercero", "TER-001"),
                row.get("Débito", ""),
                row.get("Verificado", "S"),
                row.get("Crédito", ""),
            ])

        # Write to a temp file path directly
        tmp = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
        tmp_path = tmp.name
        tmp.close()  # Close the file handle first
        wb.save(tmp_path)
        wb.close()
        return Path(tmp_path)

    def test_parse_valid_debito(self):
        rows = [{"Fecha": "15/01/2026", "Débito": "500.00"}]
        path = self._create_test_excel(rows)

        try:
            registros, hojas_leidas, hojas_omitidas = self.parser.parse(path)

            assert len(registros) == 1
            assert registros[0].debito == Decimal("500.00")
            assert registros[0].credito == Decimal("0.00")
            assert registros[0].valor_firmado == Decimal("500.00")
            assert len(hojas_leidas) == 1
            assert len(hojas_omitidas) == 0
        finally:
            path.unlink()

    def test_parse_valid_credito(self):
        rows = [{"Fecha": "15/01/2026", "Crédito": "300.00"}]
        path = self._create_test_excel(rows)

        try:
            registros, _, _ = self.parser.parse(path)

            assert len(registros) == 1
            assert registros[0].credito == Decimal("300.00")
            assert registros[0].debito == Decimal("0.00")
            assert registros[0].valor_firmado == Decimal("-300.00")
        finally:
            path.unlink()

    def test_parse_both_debito_credito_raises(self):
        rows = [{"Fecha": "15/01/2026", "Débito": "500.00", "Crédito": "300.00"}]
        path = self._create_test_excel(rows)

        try:
            with pytest.raises(ValidationError, match="Débito y Crédito al mismo tiempo"):
                self.parser.parse(path)
        finally:
            path.unlink()

    def test_parse_negative_amount_raises(self):
        rows = [{"Fecha": "15/01/2026", "Débito": "-500.00"}]
        path = self._create_test_excel(rows)

        try:
            with pytest.raises(ValidationError, match="Débito o Crédito negativo"):
                self.parser.parse(path)
        finally:
            path.unlink()

    def test_parse_invalid_date_format(self):
        rows = [{"Fecha": "invalid-date", "Débito": "500.00"}]
        path = self._create_test_excel(rows)

        try:
            with pytest.raises(ValidationError, match="Fecha no válida"):
                self.parser.parse(path)
        finally:
            path.unlink()

    def test_parse_iso_date_format(self):
        rows = [{"Fecha": "2026-01-15", "Débito": "500.00"}]
        path = self._create_test_excel(rows)

        try:
            registros, _, _ = self.parser.parse(path)
            assert registros[0].fecha == date(2026, 1, 15)
        finally:
            path.unlink()

    def test_parse_multiple_sheets(self):
        wb = Workbook()
        ws1 = wb.active
        ws1.title = "Enero"
        headers = [
            "Cuenta", "Fecha", "IdCuentaContableDocumento", "Nota",
            "IdTercero", "Débito", "Verificado", "Crédito"
        ]
        ws1.append(headers)
        ws1.append(["123", "15/01/2026", "DOC-1", "Nota", "TER-1", "500.00", "S", ""])

        ws2 = wb.create_sheet("Febrero")
        ws2.append(headers)
        ws2.append(["456", "20/02/2026", "DOC-2", "Nota", "TER-2", "", "S", "300.00"])

        tmp = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
        tmp_path = tmp.name
        tmp.close()
        wb.save(tmp_path)
        wb.close()
        path = Path(tmp_path)

        try:
            registros, hojas_leidas, hojas_omitidas = self.parser.parse(path)

            assert len(registros) == 2
            assert len(hojas_leidas) == 2
            assert hojas_leidas[0]["hoja"] == "Enero"
            assert hojas_leidas[1]["hoja"] == "Febrero"
            assert len(hojas_omitidas) == 0
        finally:
            try:
                path.unlink()
            except PermissionError:
                pass  # Windows file locking

    def test_parse_sheet_without_required_columns_skipped(self):
        wb = Workbook()
        ws1 = wb.active
        ws1.title = "Valida"
        headers = [
            "Cuenta", "Fecha", "IdCuentaContableDocumento", "Nota",
            "IdTercero", "Débito", "Verificado", "Crédito"
        ]
        ws1.append(headers)
        ws1.append(["123", "15/01/2026", "DOC-1", "Nota", "TER-1", "500.00", "S", ""])

        ws2 = wb.create_sheet("Invalida")
        ws2.append(["Columna1", "Columna2"])  # Wrong headers
        ws2.append(["data", "data"])

        tmp = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
        tmp_path = tmp.name
        tmp.close()
        wb.save(tmp_path)
        wb.close()
        path = Path(tmp_path)

        try:
            registros, hojas_leidas, hojas_omitidas = self.parser.parse(path)

            assert len(registros) == 1
            assert len(hojas_leidas) == 1
            assert hojas_leidas[0]["hoja"] == "Valida"
            assert "Invalida" in hojas_omitidas
        finally:
            try:
                path.unlink()
            except PermissionError:
                pass

    def test_parse_empty_sheet_skipped(self):
        wb = Workbook()
        ws1 = wb.active
        ws1.title = "Valida"
        headers = [
            "Cuenta", "Fecha", "IdCuentaContableDocumento", "Nota",
            "IdTercero", "Débito", "Verificado", "Crédito"
        ]
        ws1.append(headers)
        ws1.append(["123", "15/01/2026", "DOC-1", "Nota", "TER-1", "500.00", "S", ""])

        ws2 = wb.create_sheet("Vacia")
        # No headers, no data

        tmp = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
        tmp_path = tmp.name
        tmp.close()
        wb.save(tmp_path)
        wb.close()
        path = Path(tmp_path)

        try:
            registros, hojas_leidas, hojas_omitidas = self.parser.parse(path)

            assert len(registros) == 1
            assert len(hojas_leidas) == 1
            assert "Vacia" in hojas_omitidas
        finally:
            try:
                path.unlink()
            except PermissionError:
                pass

    def test_parse_no_valid_sheets_raises(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "Invalida"
        ws.append(["Col1", "Col2"])
        ws.append(["a", "b"])

        tmp = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
        tmp_path = tmp.name
        tmp.close()
        wb.save(tmp_path)
        wb.close()
        path = Path(tmp_path)

        try:
            with pytest.raises(ValidationError, match="No se encontraron registros"):
                self.parser.parse(path)
        finally:
            try:
                path.unlink()
            except PermissionError:
                pass


if __name__ == "__main__":
    pytest.main([__file__, "-v"])