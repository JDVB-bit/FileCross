"""Service layer orchestrating the reconciliation pipeline."""

from pathlib import Path
import shutil
import uuid

from config import config
from domain import ReconciliationResult, ReconciliationSummary
from parsers import create_bank_parser, create_accounting_parser
from reconciliation import ReconciliationEngine
from output import ExcelReportWriter
from exceptions import FileCrossError


class ReconciliationService:
    """Orchestrates the full reconciliation process."""

    def __init__(
        self,
        bank_parser=None,
        accounting_parser=None,
        engine=None,
        writer=None,
    ):
        self.bank_parser = bank_parser or create_bank_parser()
        self.accounting_parser = accounting_parser or create_accounting_parser()
        self.engine = engine or ReconciliationEngine(date_tolerance_days=config.DATE_TOLERANCE_DAYS)
        self.writer = writer or ExcelReportWriter()

    def process(self, pdf_bytes: bytes, excel_bytes: bytes) -> ReconciliationSummary:
        """
        Process uploaded files and return a summary.

        Args:
            pdf_bytes: Bank statement PDF content
            excel_bytes: Accounting records Excel content

        Returns:
            ReconciliationSummary with counts and download ID
        """
        session_id = uuid.uuid4().hex
        session_dir = config.OUTPUT_DIR / session_id
        session_dir.mkdir(parents=True, exist_ok=True)

        pdf_path = session_dir / "extracto_bancario.pdf"
        excel_path = session_dir / "archivo_contable.xlsx"
        result_path = session_dir / "conciliacion_resultado.xlsx"

        try:
            # Save uploaded files
            pdf_path.write_bytes(pdf_bytes)
            excel_path.write_bytes(excel_bytes)

            # Parse
            movimientos_banco = self.bank_parser.parse(pdf_path)
            registros_contables, hojas_leidas, hojas_omitidas = self.accounting_parser.parse(excel_path)

            # Reconcile
            result = self.engine.reconcile(movimientos_banco, registros_contables)
            result.hojas_procesadas = hojas_leidas
            result.hojas_omitidas = hojas_omitidas

            # Write report
            self.writer.write(result, result_path)

            # Clean up source files (keep only result)
            pdf_path.unlink(missing_ok=True)
            excel_path.unlink(missing_ok=True)

            return ReconciliationSummary(
                id=session_id,
                movimientos_banco=result.movimientos_banco_total,
                registros_contables=result.registros_contables_total,
                pestanas_procesadas=len(hojas_leidas),
                conciliados=result.conciliados_count,
                pendientes_banco=result.pendientes_banco_count,
                pendientes_contables=result.pendientes_contables_count,
            )

        except FileCrossError:
            # Clean up on known errors
            if session_dir.exists():
                shutil.rmtree(session_dir, ignore_errors=True)
            raise
        except Exception as e:
            # Clean up on unexpected errors
            if session_dir.exists():
                shutil.rmtree(session_dir, ignore_errors=True)
            raise FileCrossError(f"Error interno: {e}", original=e) from e