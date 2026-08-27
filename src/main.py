from pathlib import Path
from datetime import datetime
import re
import pandas as pd


# ============================================================
# CONFIGURACIÓN
# ============================================================

BASE_DIR = Path(__file__).resolve().parent.parent

MATERIA_PRIMA = BASE_DIR / "materia-prima"
OUTPUTS = BASE_DIR / "outputs"

# Extensiones de Excel que vamos a procesar
EXTENSIONES_EXCEL = {".xlsx", ".xlsm"}


# ============================================================
# FUNCIONES
# ============================================================

def limpiar_nombre(nombre: str) -> str:
    """
    Limpia un nombre para que pueda utilizarse como
    nombre de archivo o carpeta en Windows.
    """

    # Caracteres no permitidos en Windows:
    # < > : " / \ | ? *
    nombre = re.sub(r'[<>:"/\\|?*]', '_', nombre)

    # Eliminar espacios al principio/final
    nombre = nombre.strip()

    # Evitar nombres que terminen en punto o espacio
    nombre = nombre.rstrip(". ")

    return nombre


def procesar_excel(archivo: Path):
    """
    Procesa un archivo Excel completo y genera
    un CSV por cada hoja.
    """

    print()
    print("=" * 70)
    print(f"Procesando: {archivo.name}")
    print("=" * 70)

    # --------------------------------------------------------
    # Fecha del archivo
    # --------------------------------------------------------

    fecha_archivo = datetime.fromtimestamp(
        archivo.stat().st_mtime
    )

    fecha_texto = fecha_archivo.strftime("%Y-%m-%d")

    # Nombre del Excel sin extensión
    nombre_excel = limpiar_nombre(archivo.stem)

    # --------------------------------------------------------
    # Crear carpeta de salida
    # --------------------------------------------------------

    carpeta_salida = OUTPUTS / f"{nombre_excel}_{fecha_texto}"

    carpeta_salida.mkdir(
        parents=True,
        exist_ok=True
    )

    print(f"Salida: {carpeta_salida}")

    # --------------------------------------------------------
    # Abrir Excel
    # --------------------------------------------------------

    try:
        excel = pd.ExcelFile(archivo)
    except Exception as e:
        print(f"ERROR abriendo {archivo.name}: {e}")
        return 0

    print(f"Hojas encontradas: {len(excel.sheet_names)}")

    archivos_generados = 0

    # --------------------------------------------------------
    # Procesar cada hoja
    # --------------------------------------------------------

    for hoja in excel.sheet_names:

        print()
        print(f"  -> Hoja: {hoja}")

        try:

            # Leer hoja completa
            df = pd.read_excel(
                excel,
                sheet_name=hoja
            )

            # Limpiar nombre de hoja para utilizarlo como archivo
            nombre_hoja = limpiar_nombre(hoja)

            # Nombre final del CSV
            nombre_csv = (
                f"{nombre_excel}_{nombre_hoja}.csv"
            )

            ruta_csv = carpeta_salida / nombre_csv

            # ------------------------------------------------
            # Guardar CSV
            #
            # utf-8-sig:
            # UTF-8 + BOM.
            #
            # Esto suele funcionar muy bien con Excel
            # en Windows y evita problemas con:
            #
            # á é í ó ú ñ € ü ç
            # ------------------------------------------------

            df.to_csv(
                ruta_csv,
                index=False,
                encoding="utf-8-sig",
                sep=";",
                quoting=1,
                lineterminator="\n"
            )

            print(
                f"     OK -> {nombre_csv} "
                f"({len(df)} filas, {len(df.columns)} columnas)"
            )

            archivos_generados += 1

        except Exception as e:

            print(
                f"     ERROR procesando hoja '{hoja}': {e}"
            )

    return archivos_generados


# ============================================================
# PROGRAMA PRINCIPAL
# ============================================================

def main():

    print()
    print("=" * 70)
    print("        PROCESADOR EXCEL -> CSV")
    print("=" * 70)
    print()

    # Crear carpetas si no existen
    MATERIA_PRIMA.mkdir(
        parents=True,
        exist_ok=True
    )

    OUTPUTS.mkdir(
        parents=True,
        exist_ok=True
    )

    # --------------------------------------------------------
    # Buscar archivos Excel
    # --------------------------------------------------------

    archivos_excel = [
        archivo
        for archivo in MATERIA_PRIMA.iterdir()
        if archivo.is_file()
        and archivo.suffix.lower() in EXTENSIONES_EXCEL
    ]

    # Ordenar por nombre
    archivos_excel.sort(
        key=lambda x: x.name.lower()
    )

    # --------------------------------------------------------
    # Si no hay Excel
    # --------------------------------------------------------

    if not archivos_excel:

        print("No se encontraron archivos Excel.")
        print()
        print(
            f"Coloca los archivos Excel en:"
        )
        print(
            f"  {MATERIA_PRIMA}"
        )
        print()

        return

    # --------------------------------------------------------
    # Mostrar archivos encontrados
    # --------------------------------------------------------

    print(
        f"Archivos Excel encontrados: {len(archivos_excel)}"
    )

    for archivo in archivos_excel:
        print(f"  - {archivo.name}")

    print()

    # --------------------------------------------------------
    # Procesar
    # --------------------------------------------------------

    total_csv = 0
    archivos_procesados = 0

    for archivo in archivos_excel:

        cantidad = procesar_excel(archivo)

        if cantidad > 0:
            archivos_procesados += 1
            total_csv += cantidad

    # --------------------------------------------------------
    # Resumen
    # --------------------------------------------------------

    print()
    print("=" * 70)
    print("RESUMEN")
    print("=" * 70)

    print(
        f"Excel encontrados:   {len(archivos_excel)}"
    )

    print(
        f"Excel procesados:     {archivos_procesados}"
    )

    print(
        f"CSV generados:        {total_csv}"
    )

    print()
    print(
        f"Los archivos están en:"
    )
    print(
        f"  {OUTPUTS}"
    )

    print()
    print("Proceso terminado.")
    print()


# ============================================================
# EJECUTAR
# ============================================================

if __name__ == "__main__":
    main()
