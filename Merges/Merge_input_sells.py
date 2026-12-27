import pandas as pd
import numpy as np
from openpyxl import load_workbook
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent 
file = BASE_DIR / "input_ventas.xlsx"

config = {"Sheet": []}

dfs = {}

for sheet, columns in config.items():
    df = pd.read_excel(file, sheet_name=sheet, dtype=str)

    if columns:
        df = df.drop(columns=columns, errors="ignore")
    dfs[sheet] = df

df_ventas = dfs["Sheet"]

# Asegurar que MONTO_VENTA sea numérico
df_ventas["MONTO_VENTA"] = pd.to_numeric(
    df_ventas["MONTO_VENTA"], errors="coerce"
).fillna(0)

# Total de ventas por vendedor
total_por_vendedor = df_ventas.groupby("VENDEDOR")["MONTO_VENTA"].transform("sum")

# Definir porcentaje según la regla
porcentaje = np.where(total_por_vendedor > 280_000_000, 0.05, 0.02)

# Crear columna COMISION
df_ventas["COMISION"] = (df_ventas["MONTO_VENTA"] * porcentaje).round(2)

# Agrupar por VENDEDOR
resumen = df_ventas.groupby("VENDEDOR", as_index=False).agg(
    TOTAL_VENTA=("MONTO_VENTA", "sum"),
    TOTAL_COMISION=("COMISION", "sum"),
    NUM_VENTAS=("MONTO_VENTA", "count"),
)

resumen["PORCENTAJE"] = np.where(resumen["TOTAL_VENTA"] > 280_000_000, "5%", "2%")

print(resumen)

# Escribir nombre del archivo de salida
archivo = "Comisiones_Vendedores.xlsx"

with pd.ExcelWriter(archivo, engine="openpyxl") as writer:
    resumen.to_excel(writer, sheet_name="Resumen", index=False)

    ws = writer.sheets["Resumen"]
    headers = [cell.value for cell in ws[1]]

    col_total = headers.index("TOTAL_VENTA") + 1
    col_comision = headers.index("TOTAL_COMISION") + 1

    formato_moneda = '"$"#,##0'
    for row in range(2, ws.max_row + 1):
        ws.cell(row=row, column=col_total).number_format = formato_moneda
        ws.cell(row=row, column=col_comision).number_format = formato_moneda
