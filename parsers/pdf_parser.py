"""PDF bank statement parser using pdfplumber."""

from collections.abc import Sequence
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
import re
import logging

import pdfplumber

from config import config
from domain import BankMovement
from exceptions import ParseError, ValidationError


logger = logging.getLogger(__name__)


class PdfBankParser:
    """Parses bank statement PDFs to extract movements."""

    def parse(self, file_path: Path) -> Sequence[BankMovement]:
        """Extract movements from a bank statement PDF."""
        movimientos = []
        anio = None
        lineas_no_parseadas = 0

        try:
            with pdfplumber.open(file_path) as documento:
                for pagina in documento.pages:
                    texto = pagina.extract_text() or ""

                    if anio is None:
                        anio = self._extraer_anio(texto)

                    for linea in texto.splitlines():
                        movimiento = self._parsear_linea(linea, anio, pagina.page_number)
                        if movimiento:
                            movimientos.append(movimiento)
                        elif linea.strip() and not linea.strip().startswith(("HASTA:", "FECHA", "SALDO")):
                            lineas_no_parseadas += 1

        except pdfplumber.utils.exceptions.PdfminerException as e:
            raise ParseError("El PDF está corrupto o no es un PDF válido.", original=e) from e
        except Exception as e:
            raise ParseError(f"Error al leer el PDF: {e}", original=e) from e

        if not movimientos:
            raise ValidationError(
                "No se encontraron movimientos en el PDF. "
                "Verifica que sea un extracto bancario con texto seleccionable."
            )

        # Log warning for unparsed lines
        if lineas_no_parseadas > 0:
            logger.warning(f"{lineas_no_parseadas} líneas no se pudieron parsear en el PDF")

        return movimientos

    def _extraer_anio(self, texto: str) -> int | None:
        """Extract year from PDF text."""
        coincidencia = config.YEAR_REGEX.search(texto)
        if coincidencia:
            return int(coincidencia.group(1))
        return None

    def _parsear_linea(self, linea: str, anio: int | None, pagina: int) -> BankMovement | None:
        """Parse a single line from the PDF."""
        coincidencia = config.MOVIMIENTO_REGEX.match(linea)
        if not coincidencia:
            return None

        fecha_texto, descripcion, valor_texto, saldo_texto = coincidencia.groups()

        try:
            dia, mes = map(int, fecha_texto.split("/"))
        except ValueError:
            return None

        if anio is None:
            anio = datetime.now().year

        try:
            fecha = date(anio, mes, dia)
        except ValueError:
            return None

        try:
            valor = self._convertir_decimal(valor_texto)
            saldo = self._convertir_decimal(saldo_texto)
        except ValueError:
            return None

        return BankMovement(
            fecha=fecha,
            descripcion=descripcion.strip(),
            valor=valor,
            saldo=saldo,
            pagina=pagina,
        )

    def _convertir_decimal(self, valor: str | None) -> Decimal:
        """Convert a string to Decimal with 2 decimal places."""
        if valor is None or str(valor).strip() == "":
            return Decimal("0.00")
        texto = str(valor).strip().replace("$", "").replace(",", "")
        try:
            return Decimal(texto).quantize(config.DECIMAL_QUANTIZE)
        except InvalidOperation as e:
            raise ValueError(f"Valor monetario no válido: {valor}") from e