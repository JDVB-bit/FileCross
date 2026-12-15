"""Excel accounting records parser using openpyxl."""

from collections.abc import Sequence
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import load_workbook

from config import config
from domain import AccountingRecord
from exceptions import ParseError, ValidationError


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

        encabezados = [str(v).strip() if v is not None else "" for v in encabezados]
        posiciones = {nombre: idx for idx, nombre in enumerate(encabezados)}

        if not all(col in posiciones for col in config.ACCOUNTING_COLUMNS):
            # Check if sheet has any data rows
            if any(any(v is not None for v in fila) for fila in filas[1:]):
                return None
            return None

        registros_hoja = []
        for num_fila, fila in enumerate(filas[1:], start=2):
            if not any(v is not None for v in fila):
                continue

            registro = self._parsear_fila(fila, posiciones, hoja.title, num_fila)
            if registro:
                registros_hoja.append(registro)

        return (registros_hoja, len(registros_hoja)) if registros_hoja else None

    def _parsear_fila(
        self, fila: tuple, posiciones: dict, hoja_nombre: str, num_fila: int
    ) -> AccountingRecord | None:
        """Parse a single row into an AccountingRecord."""
        try:
            # Extract raw values
            raw = {
                col: fila[posiciones[col]] if posiciones[col] < len(fila) else None
                for col in config.ACCOUNTING_COLUMNS
            }

            # Parse date
            fecha = self._parsear_fecha(raw["Fecha"], hoja_nombre, num_fila)

            # Parse decimals
            debito = self._convertir_decimal(raw["Débito"])
            credito = self._convertir_decimal(raw["Crédito"])

            # Validate
            if debito < 0 or credito < 0:
                raise ValidationError(
                    f"Débito o Crédito negativo en '{hoja_nombre}', fila {num_fila}."
                )
            if debito > 0 and credito > 0:
                raise ValidationError(
                    f"La fila {num_fila} de '{hoja_nombre}' tiene Débito y Crédito al mismo tiempo."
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

    def _parsear_fecha(self, fecha_original, hoja: str, fila: int) -> date:
        """Parse date from various formats."""
        if isinstance(fecha_original, datetime):
            return fecha_original.date()
        if isinstance(fecha_original, date):
            return fecha_original

        texto = str(fecha_original).strip()
        for fmt in ("%d/%m/%Y", "%Y-%m-%d"):
            try:
                return datetime.strptime(texto, fmt).date()
            except ValueError:
                continue

        raise ValidationError(
            f"Fecha no válida en la hoja '{hoja}', fila {fila}: {fecha_original}"
        )

    def _convertir_decimal(self, valor) -> Decimal:
        """Convert a value to Decimal with 2 decimal places."""
        if valor is None or str(valor).strip() == "":
            return Decimal("0.00")
        texto = str(valor).strip().replace("$", "").replace(",", "")
        try:
            return Decimal(texto).quantize(config.DECIMAL_QUANTIZE)
        except InvalidOperation as e:
            raise ValueError(f"Valor monetario no válido: {valor}") from e