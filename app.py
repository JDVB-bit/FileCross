import re
import uuid
from collections import defaultdict, deque
from datetime import datetime, date
from decimal import Decimal, InvalidOperation
from pathlib import Path

import pdfplumber
from flask import Flask, render_template, request, send_from_directory
from openpyxl import load_workbook, Workbook
from werkzeug.utils import secure_filename

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 30 * 1024 * 1024

carpeta_salida = Path("resultados")
carpeta_salida.mkdir(exist_ok=True)

columnas_banco = ["Fecha", "Descripción", "Valor", "Saldo", "Página"]
columnas_contables = [
    "Cuenta", "Fecha", "IdCuentaContableDocumento", "Nota",
    "IdTercero", "Débito", "Verificado", "Crédito"
]

patron_movimiento = re.compile(
    r"^\s*(\d{1,2}/\d{1,2})\s+(.+?)\s+(-?[\d,]*\.\d{2})\s+([\d,]*\.\d{2})\s*$"
)

def convertir_decimal(valor):
    if valor is None or str(valor).strip() == "":
        return Decimal("0.00")
    texto = str(valor).strip().replace("$", "").replace(",", "")
    try:
        return Decimal(texto).quantize(Decimal("0.01"))
    except InvalidOperation:
        raise ValueError(f"Valor monetario no válido: {valor}")

def extraer_movimientos_pdf(ruta):
    movimientos = []
    anio = None

    with pdfplumber.open(ruta) as documento:
        for pagina in documento.pages:
            texto = pagina.extract_text() or ""

            if anio is None:
                coincidencia_anio = re.search(
                    r"HASTA:\s*(\d{4})/\d{2}/\d{2}", texto
                )
                if coincidencia_anio:
                    anio = int(coincidencia_anio.group(1))

            for linea in texto.splitlines():
                coincidencia = patron_movimiento.match(linea)
                if not coincidencia:
                    continue

                fecha_texto, descripcion, valor_texto, saldo_texto = coincidencia.groups()
                dia, mes = map(int, fecha_texto.split("/"))

                if anio is None:
                    anio = 2026

                try:
                    fecha = date(anio, mes, dia)
                except ValueError:
                    continue

                movimientos.append({
                    "Fecha": fecha,
                    "Descripción": descripcion.strip(),
                    "Valor": convertir_decimal(valor_texto),
                    "Saldo": convertir_decimal(saldo_texto),
                    "Página": pagina.page_number
                })

    if not movimientos:
        raise ValueError(
            "No se encontraron movimientos en el PDF. "
            "Verifica que sea un extracto bancario con texto seleccionable."
        )

    return movimientos

def leer_excel(ruta):
    libro = load_workbook(ruta, read_only=True, data_only=True)
    registros = []
    hojas_leidas = []
    hojas_omitidas = []

    for hoja in libro.worksheets:
        filas = hoja.iter_rows(values_only=True)
        encabezados = next(filas, None)

        if not encabezados or not any(valor is not None for valor in encabezados):
            hojas_omitidas.append(hoja.title)
            continue

        encabezados = [
            str(valor).strip() if valor is not None else ""
            for valor in encabezados
        ]
        posiciones = {nombre: indice for indice, nombre in enumerate(encabezados)}

        if not all(columna in posiciones for columna in columnas_contables):
            if any(any(valor is not None for valor in fila) for fila in filas):
                hojas_omitidas.append(hoja.title)
            continue

        cantidad_hoja = 0

        for numero, fila in enumerate(filas, start=2):
            if not any(valor is not None for valor in fila):
                continue

            registro = {
                columna: fila[posiciones[columna]]
                if posiciones[columna] < len(fila) else None
                for columna in columnas_contables
            }

            fecha_original = registro["Fecha"]

            if isinstance(fecha_original, datetime):
                fecha = fecha_original.date()
            elif isinstance(fecha_original, date):
                fecha = fecha_original
            else:
                try:
                    fecha = datetime.strptime(
                        str(fecha_original).strip(), "%d/%m/%Y"
                    ).date()
                except ValueError:
                    try:
                        fecha = datetime.strptime(
                            str(fecha_original).strip(), "%Y-%m-%d"
                        ).date()
                    except ValueError:
                        raise ValueError(
                            f"Fecha no válida en la hoja '{hoja.title}', "
                            f"fila {numero}: {fecha_original}"
                        )

            debito = convertir_decimal(registro["Débito"])
            credito = convertir_decimal(registro["Crédito"])

            if debito < 0 or credito < 0:
                raise ValueError(
                    f"Débito o Crédito negativo en '{hoja.title}', fila {numero}."
                )

            if debito > 0 and credito > 0:
                raise ValueError(
                    f"La fila {numero} de '{hoja.title}' tiene Débito y "
                    "Crédito al mismo tiempo."
                )

            registro["Fecha"] = fecha
            registro["Débito"] = debito
            registro["Crédito"] = credito
            registro["_hoja_excel"] = hoja.title
            registro["_fila_excel"] = numero
            registro["_valor_firmado"] = debito if debito > 0 else -credito
            registros.append(registro)
            cantidad_hoja += 1

        if cantidad_hoja:
            hojas_leidas.append({"hoja": hoja.title, "registros": cantidad_hoja})

    libro.close()

    if not registros:
        raise ValueError(
            "No se encontraron registros en ninguna pestaña con las ocho "
            "columnas contables requeridas."
        )

    return registros, hojas_leidas, hojas_omitidas

def clave_conciliacion(fecha, valor):
    return fecha, valor.quantize(Decimal("0.01"))

def conciliar(movimientos_banco, registros_contables):
    indices_contables = defaultdict(deque)

    for indice, registro in enumerate(registros_contables):
        valor = registro["_valor_firmado"]
        if valor != 0:
            clave = clave_conciliacion(registro["Fecha"], valor)
            indices_contables[clave].append(indice)

    conciliados = []
    pendientes_banco = []
    indices_usados = set()

    for movimiento in movimientos_banco:
        clave = clave_conciliacion(movimiento["Fecha"], movimiento["Valor"])
        cola = indices_contables.get(clave)

        if cola:
            indice = cola.popleft()
            indices_usados.add(indice)
            registro = registros_contables[indice]

            conciliados.append({
                "Fecha banco": movimiento["Fecha"],
                "Descripción banco": movimiento["Descripción"],
                "Valor banco": movimiento["Valor"],
                "Saldo banco": movimiento["Saldo"],
                "Página PDF": movimiento["Página"],
                "Hoja Excel": registro["_hoja_excel"],
                "Fila Excel": registro["_fila_excel"],
                "Cuenta": registro["Cuenta"],
                "Fecha contable": registro["Fecha"],
                "Documento": registro["IdCuentaContableDocumento"],
                "Nota": registro["Nota"],
                "Tercero": registro["IdTercero"],
                "Débito": registro["Débito"],
                "Verificado": registro["Verificado"],
                "Crédito": registro["Crédito"]
            })
        else:
            pendientes_banco.append({
                **movimiento,
                "Resultado": "No conciliado",
                "Motivo": "No se encontró un registro contable con la misma fecha y el mismo importe."
            })

    pendientes_contables = []

    for indice, registro in enumerate(registros_contables):
        if indice in indices_usados:
            continue

        pendientes_contables.append({
            "Hoja Excel": registro["_hoja_excel"],
            "Fila Excel": registro["_fila_excel"],
            "Cuenta": registro["Cuenta"],
            "Fecha": registro["Fecha"],
            "IdCuentaContableDocumento": registro["IdCuentaContableDocumento"],
            "Nota": registro["Nota"],
            "IdTercero": registro["IdTercero"],
            "Débito": registro["Débito"],
            "Verificado": registro["Verificado"],
            "Crédito": registro["Crédito"],
            "Resultado": "No conciliado",
            "Motivo": "No se encontró un movimiento bancario con la misma fecha y el mismo importe."
        })

    return conciliados, pendientes_banco, pendientes_contables

def guardar_resultado(
    ruta, movimientos_banco, conciliados, pendientes_banco,
    pendientes_contables, registros_contables, hojas_leidas, hojas_omitidas
):
    libro = Workbook()
    resumen = libro.active
    resumen.title = "Resumen"

    resumen.append(["Concepto", "Cantidad"])
    resumen.append(["Movimientos extraídos del banco", len(movimientos_banco)])
    resumen.append(["Registros contables de todas las pestañas", len(registros_contables)])
    resumen.append(["Conciliados", len(conciliados)])
    resumen.append(["Pendientes del banco", len(pendientes_banco)])
    resumen.append(["Pendientes de contabilidad", len(pendientes_contables)])
    resumen.append([])
    resumen.append(["Pestañas contables procesadas", "Registros"])
    for elemento in hojas_leidas:
        resumen.append([elemento["hoja"], elemento["registros"]])

    if hojas_omitidas:
        resumen.append([])
        resumen.append(["Pestañas omitidas por no tener la estructura contable"])
        for nombre in hojas_omitidas:
            resumen.append([nombre])

    resumen.append([])
    resumen.append(["Criterio de conciliación"])
    resumen.append(["Coincidencia exacta por fecha e importe con signo."])
    resumen.append(["Banco positivo se compara con Débito; banco negativo con Crédito."])
    resumen.append(["Cada registro contable se utiliza como máximo una vez."])

    hojas = [
        ("Movimientos banco", movimientos_banco),
        ("Conciliados", conciliados),
        ("Pendientes banco", pendientes_banco),
        ("Pendientes contab", pendientes_contables)
    ]

    for nombre, registros in hojas:
        hoja = libro.create_sheet(nombre)
        if not registros:
            hoja.append(["Sin registros"])
            continue

        encabezados = list(registros[0].keys())
        hoja.append(encabezados)

        for registro in registros:
            valores = []
            for columna in encabezados:
                valor = registro.get(columna)
                if isinstance(valor, Decimal):
                    valor = float(valor)
                elif isinstance(valor, date):
                    valor = valor.isoformat()
                valores.append(valor)
            hoja.append(valores)

    for hoja in libro.worksheets:
        hoja.freeze_panes = "A2"
        hoja.auto_filter.ref = hoja.dimensions
        for columna in hoja.columns:
            letra = columna[0].column_letter
            ancho = min(
                max(len(str(celda.value or "")) for celda in columna) + 2,
                48
            )
            hoja.column_dimensions[letra].width = max(ancho, 12)

    libro.save(ruta)

@app.route("/", methods=["GET", "POST"])
def inicio():
    resultado = None
    error = None

    if request.method == "POST":
        carpeta_cruce = None
        try:
            archivo_pdf = request.files.get("archivo_pdf")
            archivo_excel = request.files.get("archivo_excel")

            if not archivo_pdf or not archivo_pdf.filename:
                raise ValueError("Selecciona el extracto bancario en PDF.")
            if not archivo_excel or not archivo_excel.filename:
                raise ValueError("Selecciona el archivo contable en Excel.")

            if Path(secure_filename(archivo_pdf.filename)).suffix.lower() != ".pdf":
                raise ValueError("El extracto bancario debe ser un PDF.")
            if Path(secure_filename(archivo_excel.filename)).suffix.lower() not in {".xlsx", ".xlsm"}:
                raise ValueError("El archivo contable debe ser XLSX o XLSM.")

            identificador = uuid.uuid4().hex
            carpeta_cruce = carpeta_salida / identificador
            carpeta_cruce.mkdir(parents=True)

            ruta_pdf = carpeta_cruce / "extracto_bancario.pdf"
            ruta_excel = carpeta_cruce / "archivo_contable.xlsx"
            ruta_resultado = carpeta_cruce / "conciliacion_resultado.xlsx"

            archivo_pdf.save(ruta_pdf)
            archivo_excel.save(ruta_excel)

            movimientos_banco = extraer_movimientos_pdf(ruta_pdf)
            registros_contables, hojas_leidas, hojas_omitidas = leer_excel(ruta_excel)

            conciliados, pendientes_banco, pendientes_contables = conciliar(
                movimientos_banco, registros_contables
            )

            guardar_resultado(
                ruta_resultado,
                movimientos_banco,
                conciliados,
                pendientes_banco,
                pendientes_contables,
                registros_contables,
                hojas_leidas,
                hojas_omitidas
            )

            ruta_pdf.unlink(missing_ok=True)
            ruta_excel.unlink(missing_ok=True)

            resultado = {
                "id": identificador,
                "movimientos_banco": len(movimientos_banco),
                "registros_contables": len(registros_contables),
                "pestanas_procesadas": len(hojas_leidas),
                "conciliados": len(conciliados),
                "pendientes_banco": len(pendientes_banco),
                "pendientes_contables": len(pendientes_contables)
            }

        except Exception as excepcion:
            error = str(excepcion)
            if carpeta_cruce and carpeta_cruce.exists():
                import shutil
                shutil.rmtree(carpeta_cruce, ignore_errors=True)

    return render_template("index.html", resultado=resultado, error=error)

@app.route("/descargar/<identificador>")
def descargar(identificador):
    if not identificador.isalnum() or len(identificador) != 32:
        return "Identificador no válido", 404

    carpeta = carpeta_salida / identificador
    if not carpeta.is_dir():
        return "Resultado no encontrado", 404

    return send_from_directory(
        carpeta,
        "conciliacion_resultado.xlsx",
        as_attachment=True
    )

if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=False)