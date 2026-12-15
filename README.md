# Conciliación bancaria local

## Requisitos
- Python 3.10 o superior
- Windows, macOS o Linux

## Instalación en Windows (PowerShell)
```powershell
python -m venv venv
.\venv\Scripts\Activate.ps1
pip install -r requirements.txt
python app.py
```

Abre http://127.0.0.1:5000 en el navegador. Mantén abierta la terminal mientras utilizas la aplicación.

## Archivos aceptados
- Extracto bancario PDF con texto seleccionable.
- Archivo contable XLSX o XLSM con las columnas:
  Cuenta, Fecha, IdCuentaContableDocumento, Nota, IdTercero, Débito, Verificado, Crédito.

## Regla inicial de conciliación
Se busca coincidencia exacta por fecha y valor:
- Valor positivo del banco contra Débito.
- Valor negativo del banco contra Crédito.

Cada registro contable se utiliza como máximo una vez. Las coincidencias se muestran en una hoja separada del Excel de salida.

## Privacidad
La aplicación escucha únicamente en 127.0.0.1 y procesa los archivos en el equipo. Los archivos originales se eliminan de la carpeta temporal del cruce al terminar correctamente. Los informes quedan en `resultados/`.

## Importante
Esta es una primera versión para validar el formato y las reglas. No se debe considerar conciliación contable definitiva sin revisar las coincidencias, especialmente los movimientos agrupados, comisiones y diferencias de fecha o valor.
