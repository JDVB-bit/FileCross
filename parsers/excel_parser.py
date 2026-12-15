"""Excel accounting records parser using openpyxl."""

from collections.abc import Sequence
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
import re
import logging

from openpyxl import load_workbook

from config import config
from domain import AccountingRecord
from exceptions import ParseError, ValidationError


logger = logging.getLogger(__name__)


def _normalizar_cabecera(texto: str) -> str:
    """Normalize header for comparison: strip, lower, remove accents."""
    if not texto:
        return ""
    texto = str(texto).strip().lower()
    # Remove accents
    replacements = {
        'á': 'a', 'é': 'e', 'í': 'i', 'ó': 'o', 'ú': 'u',
        'ñ': 'n', 'ü': 'u'
    }
    for a, b in replacements.items():
        texto = texto.replace(a, b)
    return texto


def _convertir_decimal(valor) -> Decimal:
    """Convert a value to Decimal with 2 decimal places."""
    if valor is None or str(valor).strip() == "":
        return Decimal("0.00")
    texto = str(valor).strip().replace("$", "")
    # Handle different decimal separators
    # If contains comma and dot, assume comma is decimal separator
    if ',' in texto and '.' in texto:
        if texto.rfind(',') > texto.rfind('.'):
            # Comma is decimal separator
            texto = texto.replace('.', '').replace(',', '.')
        else:
            # Dot is decimal separator
            texto = texto.replace(',', '')
    elif ',' in texto and texto.count(',') == 1:
        # Single comma, could be decimal separator
        if len(texto.split(',')[-1]) == 2:
            texto = texto.replace(',', '.')
        else:
            texto = texto.replace(',', '')
    elif '.' in texto and texto.count('.') == 1:
        # Single dot, could be decimal separator
        if len(texto.split('.')[-1]) == 2:
            pass  # Keep as is
        else:
            texto = texto.replace('.', '')
    # Handle parentheses as negative (accounting format)
    if texto.startswith('(') and texto.endswith(')'):
        texto = '-' + texto[1:-1]
    try:
        return Decimal(texto).quantize(config.DECIMAL_QUANTIZE)
    except InvalidOperation as e:
        raise ValueError(f"Valor monetario no válido: {valor}") from e


def _parsear_fecha(fecha_original, hoja: str, fila: int) -> date:
    """Parse date from various formats."""
    if isinstance(fecha_original, datetime):
        return fecha_original.date()
    if isinstance(fecha_original, date):
        return fecha_original

    # Handle Excel serial date numbers
    if isinstance(fecha_original, (int, float)):
        try:
            # Excel serial date: days since 1900-01-01 (with 1900 leap year bug)
            if fecha_original > 60:  # After 1900-02-28
                base_date = date(1899, 12, 30)  # Excel epoch
            else:
                base_date = date(1899, 12, 31)  # Before 1900 leap year bug
            return base_date + datetime.timedelta(days=int(fecha_original))
        except Exception:
            pass

    texto = str(fecha_original).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y", "%d.%m.%Y", "%d.%m.%y"):
        try:
            return datetime.strptime(texto, fmt).date()
        except ValueError:
            continue

    raise ValidationError(
        f"Fecha no válida en la hoja '{hoja}', fila {fila}: {fecha_original}"
    )


class ExcelAccountingParser:
    """Parses accounting records from Excel files."""

    def parse(self, file_path: Path) -> tuple[Sequence[AccountingRecord], list[dict], list[str]]:
        """
        Parse accounting records from an Excel file.

        Returns:
            Tuple of (records, sheets_read, sheets_skipped)
        """
        try:
            libro = load_workbook(file_path, read_only=True, data_only=True)
        except Exception as e:
            raise ParseError("El archivo Excel está corrupto o no es un XLSX/XLSM válido.", original=e) from e

        try:
            return self._procesar_libro(libro)
        finally:
            libro.close()

    def _procesar_libro(self, libro) -> tuple[list[AccountingRecord], list[dict], list[str]]:
        registros = []
        hojas_leidas = []
        hojas_omitidas = []

        for hoja in libro.worksheets:
            # Reset dimensions to avoid truncated rows
            if hasattr(hoja, 'reset_dimensions'):
                hoja.reset_dimensions()

            resultado = self._procesar_hoja(hoja)
            if resultado:
                registros_hoja, cantidad = resultado
                registros.extend(registros_hoja)
                hojas_leidas.append({"hoja": hoja.title, "registros": cantidad})
            else:
                hojas_omitidas.append(hoja.title)

        if not registros:
            raise ValidationError(
                "No se encontraron registros en ninguna pestaña con las ocho "
                "columnas contables requeridas."
            )

        return registros, hojas_leidas, hojas_omitidas

    def _procesar_hoja(self, hoja) -> tuple[list[AccountingRecord], int] | None:
        """Process a single worksheet."""
        filas = list(hoja.iter_rows(values_only=True))
        if not filas:
            return None

        encabezados = filas[0]
        if not encabezados or not any(v is not None for v in encabezados):
            return None

        # Normalize headers for flexible matching
        encabezados_raw = [str(v).strip() if v is not None else "" for v in encabezados]
        encabezados_norm = [_normalizar_cabecera(h) for h in encabezados_raw]

        # Expected columns normalized
        columnas_esperadas = [_normalizar_cabecera(c) for c in config.ACCOUNTING_COLUMNS]
        posiciones = {}
        for i, h in enumerate(encabezados_norm):
            if h in columnas_esperadas:
                posiciones[h] = i

        if len(posiciones) < len(columnas_esperadas):
            # Check if sheet has any data rows
            if any(any(v is not None for v in fila) for fila in filas[1:]):
                logger.warning(f"Hoja '{hoja.title}' omitida: no tiene todas las columnas requeridas")
                return None
            return None

        registros_hoja = []
        errores_fila = []

        for num_fila, fila in enumerate(filas[1:], start=2):
            if not any(v is not None for v in fila):
                continue

            try:
                registro = self._parsear_fila(fila, posiciones, hoja.title, num_fila)
                if registro:
                    registros_hoja.append(registro)
            except ValidationError as e:
                # Re-raise critical validation errors immediately
                error_msg = str(e)
                if "Fecha no válida" in error_msg or "Débito o Crédito negativo" in error_msg or "Débito y Crédito al mismo tiempo" in error_msg:
                    raise
                errores_fila.append(f"Fila {num_fila}: {e}")
            except Exception as e:
                errores_fila.append(f"Fila {num_fila}: Error inesperado: {e}")

        if errores_fila:
            logger.warning(f"Hoja '{hoja.title}': {len(errores_fila)} filas con errores: {'; '.join(errores_fila[:5])}")

        return (registros_hoja, len(registros_hoja)) if registros_hoja else None

    def _parsear_fila(
        self, fila: tuple, posiciones: dict, hoja_nombre: str, num_fila: int
    ) -> AccountingRecord | None:
        """Parse a single row into an AccountingRecord."""
        try:
            # Extract raw values using normalized positions
            raw = {}
            for col in config.ACCOUNTING_COLUMNS:
                col_norm = _normalizar_cabecera(col)
                idx = posiciones.get(col_norm)
                if idx is not None and idx < len(fila):
                    raw[col] = fila[idx]
                else:
                    raw[col] = None

            # Parse date
            fecha = _parsear_fecha(raw["Fecha"], hoja_nombre, num_fila)

            # Parse decimals
            debito = _convertir_decimal(raw["Débito"])
            credito = _convertir_decimal(raw["Crédito"])

            # Validate
            if debito < 0 or credito < 0:
                raise ValidationError(
                    f"Débito o Crédito negativo en '{hoja_nombre}', fila {num_fila}."
                )
            if debito > 0 and credito > 0:
                raise ValidationError(
                    f"Débito y Crédito al mismo tiempo."
                )

            return AccountingRecord(
                cuenta=str(raw["Cuenta"] or "").strip(),
                fecha=fecha,
                id_documento=str(raw["IdCuentaContableDocumento"] or "").strip(),
                nota=str(raw["Nota"] or "").strip(),
                id_tercero=str(raw["IdTercero"] or "").strip(),
                debito=debito,
                verificado=str(raw["Verificado"] or "").strip(),
                credito=credito,
                hoja_excel=hoja_nombre,
                fila_excel=num_fila,
            )

        except ValidationError:
            raise
        except Exception as e:
            raise ValidationError(
                f"Error en '{hoja_nombre}', fila {num_fila}: {e}"
            ) from e