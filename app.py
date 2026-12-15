"""Bank Reconciliation - Local file processing tool.

Compares bank statement PDFs against Excel accounting records
and produces a multi-sheet reconciliation report.
"""

import os
import shutil
import time
from pathlib import Path
from flask import Flask, render_template, request, send_from_directory
from werkzeug.utils import secure_filename

from config import config
from services.reconciliation_service import ReconciliationService
from exceptions import (
    ParseError,
    ValidationError,
    ReconciliationError,
    OutputError,
    FileCrossError,
)


# Configure output directory from environment (for Render deployment)
output_dir = Path(os.environ.get("OUTPUT_DIR", config.OUTPUT_DIR))
output_dir.mkdir(parents=True, exist_ok=True)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = config.MAX_CONTENT_LENGTH

service = ReconciliationService()


def _validar_magic_bytes(pdf_bytes: bytes, excel_bytes: bytes) -> None:
    """Validate file magic bytes to prevent extension spoofing."""
    if not pdf_bytes.startswith(b'%PDF'):
        raise ValidationError("El archivo PDF no es válido (magic bytes incorrectos).")
    # Excel magic bytes: PK (ZIP), or older formats
    if not (excel_bytes.startswith(b'PK') or
            excel_bytes.startswith(b'\xd0\xcf\x11\xe0') or  # OLE
            excel_bytes.startswith(b'\x09\x08\x10\x00')):   # BIFF
        raise ValidationError("El archivo Excel no es válido (magic bytes incorrectos).")


def _limpiar_resultados_antiguos(max_age_hours: int = 24) -> None:
    """Clean up old result directories."""
    now = time.time()
    max_age_seconds = max_age_hours * 3600
    try:
        for item in output_dir.iterdir():
            if item.is_dir():
                try:
                    mtime = item.stat().st_mtime
                    if now - mtime > max_age_seconds:
                        shutil.rmtree(item, ignore_errors=True)
                except Exception:
                    pass  # Ignore cleanup errors
    except Exception:
        pass  # Ignore cleanup errors


@app.route("/", methods=["GET", "POST"])
def inicio():
    resultado = None
    error = None

    if request.method == "POST":
        try:
            archivo_pdf = request.files.get("archivo_pdf")
            archivo_excel = request.files.get("archivo_excel")

            if not archivo_pdf or not archivo_pdf.filename:
                raise ValidationError("Selecciona el extracto bancario en PDF.")
            if not archivo_excel or not archivo_excel.filename:
                raise ValidationError("Selecciona el archivo contable en Excel.")

            pdf_filename = secure_filename(archivo_pdf.filename)
            excel_filename = secure_filename(archivo_excel.filename)

            if Path(pdf_filename).suffix.lower() != ".pdf":
                raise ValidationError("El extracto bancario debe ser un PDF.")
            if Path(excel_filename).suffix.lower() not in {".xlsx", ".xlsm", ".xls", ".xlsb", ".csv"}:
                raise ValidationError("El archivo contable debe ser XLSX, XLSM, XLS, XLSB o CSV.")

            pdf_bytes = archivo_pdf.read()
            excel_bytes = archivo_excel.read()

            # Validate magic bytes
            _validar_magic_bytes(pdf_bytes, excel_bytes)

            resultado = service.process(pdf_bytes, excel_bytes)

        except (ValidationError, ParseError, ReconciliationError, OutputError) as e:
            error = str(e)
        except FileCrossError as e:
            error = str(e)
        except Exception as e:
            app.logger.exception("Error inesperado en conciliación")
            error = "Error interno del servidor."

    # Clean up old results on each request
    _limpiar_resultados_antiguos(max_age_hours=24)

    return render_template("index.html", resultado=resultado, error=error)


@app.errorhandler(413)
def request_entity_too_large(error):
    """Handle file too large error (413)."""
    return render_template(
        "index.html",
        error=f"El archivo supera el tamaño máximo de {config.MAX_UPLOAD_MB} MB.",
        resultado=None
    ), 413


@app.route("/descargar/<identificador>")
def descargar(identificador):
    # Validate identifier format (32 hex chars)
    import re
    if not re.fullmatch(r"[0-9a-f]{32}", identificador):
        return "Identificador no válido", 404

    carpeta = output_dir / identificador
    if not carpeta.is_dir():
        return "Resultado no encontrado", 404

    return send_from_directory(
        carpeta,
        "conciliacion_resultado.xlsx",
        as_attachment=True,
    )


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=False)