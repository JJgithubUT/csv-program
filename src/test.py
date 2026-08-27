from pathlib import Path
import pandas as pd

BASE_DIR = Path(__file__).resolve().parent.parent
MATERIA_PRIMA = BASE_DIR / "materia-prima"

archivo = MATERIA_PRIMA / "prueba.xlsx"

print(f"Archivo: {archivo}")

excel = pd.ExcelFile(archivo)

print("\nHojas encontradas:")

for hoja in excel.sheet_names:
    print(f"- {hoja}")
