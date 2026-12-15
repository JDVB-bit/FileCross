"""Report writer protocols and implementation."""

from abc import ABC, abstractmethod
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from config import config
from domain import ReconciliationResult


class ReportWriter(ABC):
    """Protocol for writing reconciliation reports."""

    @abstractmethod
    def write(self, result: ReconciliationResult, output_path: Path) -> None:
        """Write the reconciliation result to a file."""
        ...


class ExcelReportWriter:
    """Writes reconciliation results as a multi-sheet Excel file."""

    def write(self, result: ReconciliationResult, output_path: Path) -> None:
        libro = Workbook()
        self._write_resumen(libro, result)
        self._write_data_sheets(libro, result)
        self._format_all_sheets(libro)
        libro.save(output_path)

    def _write_resumen(self, libro: Workbook, result: ReconciliationResult) -> None:
        resumen = libro.active
        resumen.title = "Resumen"

        # Calculate balance totals from all movements (conciliados + pendientes_banco)
        # Reconciled items have saldo_banco, pendientes_banco have saldo
        saldos = [c.saldo_banco for c in result.conciliados] + [p.saldo for p in result.pendientes_banco]
        saldo_banco_total = sum(saldos) if saldos else Decimal("0")

        # For unmatched
        pendientes_debito = sum(p.debito for p in result.pendientes_contables)
        pendientes_credito = sum(p.credito for p in result.pendientes_contables)

        resumen.append(["Concepto", "Cantidad"])
        resumen.append(["Movimientos extraídos del banco", result.movimientos_banco_total])
        resumen.append(["Registros contables de todas las pestañas", result.registros_contables_total])
        resumen.append(["Conciliados", result.conciliados_count])
        resumen.append(["Pendientes del banco", result.pendientes_banco_count])
        resumen.append(["Pendientes de contabilidad", result.pendientes_contables_count])
        resumen.append([])
        resumen.append(["Pestañas contables procesadas", "Registros"])

        for hoja in result.hojas_procesadas:
            resumen.append([hoja["hoja"], hoja["registros"]])

        if result.hojas_omitidas:
            resumen.append([])
            resumen.append(["Pestañas omitidas por no tener la estructura contable"])
            for nombre in result.hojas_omitidas:
                resumen.append([nombre])

        resumen.append([])
        resumen.append(["Totales Conciliados"])
        # Calculate totals
        total_debito_conc = sum(c.debito for c in result.conciliados)
        total_credito_conc = sum(c.credito for c in result.conciliados)
        resumen.append(["Total Débito Conciliado", float(total_debito_conc)])
        resumen.append(["Total Crédito Conciliado", float(total_credito_conc)])
        resumen.append(["Diferencia (Débito - Crédito)", float(total_debito_conc - total_credito_conc)])

        resumen.append([])
        resumen.append(["Totales Pendientes Contables"])
        resumen.append(["Total Débito Pendiente", float(pendientes_debito)])
        resumen.append(["Total Crédito Pendiente", float(pendientes_credito)])

        resumen.append([])
        resumen.append(["Criterio de conciliación"])
        resumen.append(["Coincidencia por fecha e importe con signo."])
        resumen.append([f"Ventana de tolerancia: ±{config.DATE_TOLERANCE_DAYS} días."])
        resumen.append(["Banco positivo se compara con Débito; banco negativo con Crédito."])
        resumen.append(["Cada registro contable se utiliza como máximo una vez."])

    def _get_all_movimientos(self, result: ReconciliationResult) -> list:
        """Get all bank movements from result."""
        movimientos = []
        # From conciliados
        for c in result.conciliados:
            movimientos.append(c)
        # From pendientes_banco
        for p in result.pendientes_banco:
            # Create a simple object with needed attributes
            class MockMov:
                def __init__(self, p):
                    self.saldo = p.saldo
            movimientos.append(MockMov(p))
        return movimientos

    def _write_data_sheets(self, libro: Workbook, result: ReconciliationResult) -> None:
        sheets = [
            ("Movimientos banco", self._movimientos_to_dicts(result)),
            ("Conciliados", self._conciliados_to_dicts(result)),
            ("Pendientes banco", self._pendientes_banco_to_dicts(result)),
            ("Pendientes contab", self._pendientes_contables_to_dicts(result)),
        ]

        for nombre, registros in sheets:
            hoja = libro.create_sheet(nombre)
            if not registros:
                hoja.append(["Sin registros"])
                continue

            encabezados = list(registros[0].keys())
            hoja.append(encabezados)
            for reg in registros:
                hoja.append(self._formatear_fila(reg, encabezados))

    def _movimientos_to_dicts(self, result: ReconciliationResult) -> list[dict]:
        """Convert bank movements to dicts for export."""
        # We need to reconstruct from the result - movements are in pendientes_banco + conciliados
        movimientos = []

        # From conciliados
        for c in result.conciliados:
            movimientos.append({
                "Fecha": c.fecha_banco,
                "Descripción": c.descripcion_banco,
                "Valor": c.valor_banco,
                "Saldo": c.saldo_banco,
                "Página": c.pagina_pdf,
            })

        # From pendientes_banco
        for p in result.pendientes_banco:
            movimientos.append({
                "Fecha": p.fecha,
                "Descripción": p.descripcion,
                "Valor": p.valor,
                "Saldo": p.saldo,
                "Página": p.pagina,
            })

        # Sort by date, then page
        movimientos.sort(key=lambda m: (m["Fecha"], m["Página"]))
        return movimientos

    def _conciliados_to_dicts(self, result: ReconciliationResult) -> list[dict]:
        return [
            {
                "Fecha banco": c.fecha_banco,
                "Descripción banco": c.descripcion_banco,
                "Valor banco": c.valor_banco,
                "Saldo banco": c.saldo_banco,
                "Página PDF": c.pagina_pdf,
                "Hoja Excel": c.hoja_excel,
                "Fila Excel": c.fila_excel,
                "Cuenta": c.cuenta,
                "Fecha contable": c.fecha_contable,
                "Documento": c.id_documento,
                "Nota": c.nota,
                "Tercero": c.id_tercero,
                "Débito": c.debito,
                "Verificado": c.verificado,
                "Crédito": c.credito,
            }
            for c in result.conciliados
        ]

    def _pendientes_banco_to_dicts(self, result: ReconciliationResult) -> list[dict]:
        return [
            {
                "Fecha": p.fecha,
                "Descripción": p.descripcion,
                "Valor": p.valor,
                "Saldo": p.saldo,
                "Página": p.pagina,
                "Resultado": p.resultado,
                "Motivo": p.motivo,
            }
            for p in result.pendientes_banco
        ]

    def _pendientes_contables_to_dicts(self, result: ReconciliationResult) -> list[dict]:
        return [
            {
                "Hoja Excel": p.hoja_excel,
                "Fila Excel": p.fila_excel,
                "Cuenta": p.cuenta,
                "Fecha": p.fecha,
                "IdCuentaContableDocumento": p.id_documento,
                "Nota": p.nota,
                "IdTercero": p.id_tercero,
                "Débito": p.debito,
                "Verificado": p.verificado,
                "Crédito": p.credito,
                "Resultado": p.resultado,
                "Motivo": p.motivo,
            }
            for p in result.pendientes_contables
        ]

    def _formatear_fila(self, registro: dict, encabezados: list[str]) -> list:
        """Format a row for Excel output - prevent formula injection."""
        valores = []
        for col in encabezados:
            valor = registro.get(col)
            if isinstance(valor, Decimal):
                valores.append(float(valor))
            elif isinstance(valor, date):
                valores.append(valor.isoformat())
            elif isinstance(valor, str) and valor.startswith(('=', '+', '-', '@')):
                # Prevent formula injection by prefixing with single quote
                valores.append("'" + valor)
            else:
                valores.append(valor)
        return valores

    def _format_all_sheets(self, libro: Workbook) -> None:
        from config import config

        for hoja in libro.worksheets:
            hoja.freeze_panes = config.FREEZE_PANE_CELL
            hoja.auto_filter.ref = hoja.dimensions
            for columna in hoja.columns:
                letra = columna[0].column_letter
                ancho = min(
                    max(len(str(celda.value or "")) for celda in columna) + 2,
                    config.MAX_COLUMN_WIDTH,
                )
                hoja.column_dimensions[letra].width = max(ancho, config.MIN_COLUMN_WIDTH)