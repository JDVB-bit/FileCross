
import csv
import uuid

from pathlib import Path
from flask import Flask, render_template, request, send_from_directory
from werkzeug.utils import secure_filename

app = Flask(__name__)

archivo_a = "archivoA.txt"
archivo_b = "archivoB.txt"

separador = ';'
campo_id = "cedula"
codificacion = "utf-8-sig"

carpeta_salida = Path("resultados")

app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024

carpeta_salida.mkdir(exist_ok=True)


def validar_archivo(archivo):

    if not archivo or not archivo.filename:
        raise ValueError("Debes seleccionar los dos archivos.")

    extension = Path(secure_filename(archivo.filename)).suffix.lower()

    if extension != ".txt":
        raise ValueError("Solo se permiten archivos TXT.")


def cargar_archivo(ruta):

    registros = []

    with open(ruta, "r", encoding=codificacion, newline="") as archivo:
        lector = csv.DictReader(archivo, delimiter=separador)

        if not lector.fieldnames or campo_id not in lector.fieldnames:
            raise ValueError(
                f"No se encontro la columna '{campo_id}' en {ruta.name}"
            )

        for numero, fila in enumerate(lector, start=2):

            identificador = (fila.get(campo_id) or "").strip()

            if not identificador:
                raise ValueError(
                    f"Identificador vacio en {ruta.name}, linea {numero}"
                )

            registros.append(fila)

    return registros, lector.fieldnames


def cruzar_archivos(registros_a, registros_b):

    ids_a = {fila[campo_id].strip() for fila in registros_a}
    ids_b = {fila[campo_id].strip() for fila in registros_b}

    ids_solo_a = ids_a - ids_b
    ids_solo_b = ids_b - ids_a
    ids_comunes = ids_a & ids_b

    solo_a = [
        fila for fila in registros_a
        if fila[campo_id].strip() in ids_solo_a
    ]

    solo_b = [
        fila for fila in registros_b
        if fila[campo_id].strip() in ids_solo_b
    ]

    coincidencias = [
        fila for fila in registros_a
        if fila[campo_id].strip() in ids_comunes
    ]

    return solo_a, solo_b, coincidencias


def guardar_archivo(ruta, registros, columnas):

    with open(ruta, "w", encoding=codificacion, newline="") as archivo:

        escritor = csv.DictWriter(
            archivo,
            fieldnames=columnas,
            delimiter=separador
        )

        escritor.writeheader()
        escritor.writerows(registros)


@app.route("/", methods=["GET", "POST"])
def inicio():

    resultado = None
    error = None

    if request.method == "POST":

        carpeta_cruce = None

        try:

            archivo_a = request.files.get("archivo_a")
            archivo_b = request.files.get("archivo_b")

            validar_archivo(archivo_a)
            validar_archivo(archivo_b)

            identificador_cruce = uuid.uuid4().hex

            carpeta_cruce = carpeta_salida / identificador_cruce
            carpeta_cruce.mkdir(parents=True)

            ruta_a = carpeta_cruce / "archivoA.txt"
            ruta_b = carpeta_cruce / "archivoB.txt"

            archivo_a.save(ruta_a)
            archivo_b.save(ruta_b)

            registros_a, columnas_a = cargar_archivo(ruta_a)
            registros_b, columnas_b = cargar_archivo(ruta_b)

            solo_a, solo_b, coincidencias = cruzar_archivos(
                registros_a,
                registros_b
            )

            guardar_archivo(
                carpeta_cruce / "solo_archivo_A.txt",
                solo_a,
                columnas_a
            )

            guardar_archivo(
                carpeta_cruce / "solo_archivo_B.txt",
                solo_b,
                columnas_b
            )

            guardar_archivo(
                carpeta_cruce / "coincidentes.txt",
                coincidencias,
                columnas_a
            )

            ruta_a.unlink()
            ruta_b.unlink()

            resultado = {
                "id": identificador_cruce,
                "total_a": len(registros_a),
                "total_b": len(registros_b),
                "solo_a": len(solo_a),
                "solo_b": len(solo_b),
                "coincidentes": len(coincidencias)
            }

        except ValueError as e:
            error = str(e)

        except Exception as e:
            error = f"Error al procesar los archivos: {e}"

            if carpeta_cruce and carpeta_cruce.exists():
                import shutil
                shutil.rmtree(carpeta_cruce)

    return render_template(
        "index.html",
        resultado=resultado,
        error=error
    )


@app.route("/descargar/<identificador>/<nombre>")
def descargar(identificador, nombre):

    archivos_permitidos = {
        "solo_archivo_A.txt",
        "solo_archivo_B.txt",
        "coincidentes.txt"
    }

    if nombre not in archivos_permitidos:
        return "Archivo no permitido", 404

    if not identificador.isalnum() or len(identificador) != 32:
        return "Identificador no valido", 404

    carpeta = carpeta_salida / identificador

    if not carpeta.is_dir():
        return "Resultado no encontrado", 404

    return send_from_directory(
        carpeta,
        nombre,
        as_attachment=True
    )


if __name__ == "__main__":
    app.run(debug=True)
