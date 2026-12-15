"""Bank Reconciliation - Local file processing tool.

Compares bank statement PDFs against Excel accounting records
and produces a multi-sheet reconciliation report.
"""

import os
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
            if Path(excel_filename).suffix.lower() not in {".xlsx", ".xlsm"}:
                raise ValidationError("El archivo contable debe ser XLSX o XLSM.")

            pdf_bytes = archivo_pdf.read()
            excel_bytes = archivo_excel.read()

            resultado = service.process(pdf_bytes, excel_bytes)

        except (ValidationError, ParseError, ReconciliationError, OutputError) as e:
            error = str(e)
        except FileCrossError as e:
            error = str(e)
        except Exception as e:
            app.logger.exception("Error inesperado en conciliación")
            error = "Error interno del servidor."

    return render_template("index.html", resultado=resultado, error=error)


@app.route("/descargar/<identificador>")
def descargar(identificador):
    if not identificador.isalnum() or len(identificador) != 32:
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