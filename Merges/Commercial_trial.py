import pandas as pd
import numpy as np
from openpyxl import load_workbook
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
file = BASE_DIR / "Prueba_Commercial_Analyst_Sr.xlsx"

config = {
    "Data Cartera": [],
    "Renovaciones": [],
}

dfs = {}

for sheet, columns in config.items():
    df = pd.read_excel(file, sheet_name=sheet, dtype=str)

    if columns:
        df = df.drop(columns=columns, errors="ignore")
    dfs[sheet] = df

df_cartera = dfs["Data Cartera"]
df_renovaciones = dfs["Renovaciones"]

df_cartera["Fecha de vencimiento"] = pd.to_datetime(
    df_cartera["Fecha de vencimiento"], errors="coerce", dayfirst=False
)

#Limpiar el saldo pendiente (quitar $, comas, puntos de miles
df_cartera["Saldo pendiente"] = (
    df_cartera["Saldo pendiente"]
    .astype(str)
    .str.replace(r"[^\d.-]", "", regex=True)  # deja solo números, punto y menos
    .replace("", np.nan)
)
df_cartera["Saldo pendiente"] = pd.to_numeric(
    df_cartera["Saldo pendiente"], errors="coerce"
).fillna(0)

# Calcular días en mora
hoy = pd.Timestamp.today().normalize()
df_cartera["dias_mora"] = (hoy - df_cartera["Fecha de vencimiento"]).dt.days


# Clasificar en rangos 
def clasificar(dias):
    if pd.isna(dias) or dias <= 0:
        return "sin vencer"
    elif dias <= 30:
        return "1 a 30 dias"
    elif dias <= 60:
        return "31 a 60 dias"
    elif dias <= 90:
        return "61 a 90 dias"
    elif dias <= 120:
        return "91 a 120 dias"
    else:
        return "> 120 dias"


df_cartera["rango"] = df_cartera["dias_mora"].apply(clasificar)

# Agrupar por rango 
# Identifica tu columna de cliente: ajusta "NIT" si se llama distinto
COL_CLIENTE = "Nit"  # ← cámbialo por el nombre real

tabla = (
    df_cartera.groupby("rango")
    .agg(Dinero=("Saldo pendiente", "sum"), **{"# Clientes": (COL_CLIENTE, "nunique")})
    .reindex(
        [
            "sin vencer",
            "1 a 30 dias",
            "31 a 60 dias",
            "61 a 90 dias",
            "91 a 120 dias",
            "> 120 dias",
        ],
        fill_value=0,
    )
    .reset_index()
    .rename(columns={"rango": "Edades"})
)

archivo_salida = BASE_DIR / "Prueba_Commercial_Analyst_Sr.xlsx"
wb = load_workbook(archivo_salida)
ws = wb["1. Cuestionario"]  # ← hoja donde está la tabla

# Coordenadas de la tabla (ajústalas según tu archivo real)
fila_inicio = 11  # fila del encabezado "Edades | Dinero | # Clientes"
col_inicio = 2  # columna B

# Escribir encabezados
ws.cell(row=fila_inicio, column=col_inicio, value="Edades")
ws.cell(row=fila_inicio, column=col_inicio + 1, value="Dinero")
ws.cell(row=fila_inicio, column=col_inicio + 2, value="# Clientes")

# Escribir filas
for i, fila in tabla.iterrows():
    r = fila_inicio + 1 + i
    ws.cell(row=r, column=col_inicio, value=fila["Edades"])
    ws.cell(row=r, column=col_inicio + 1, value=fila["Dinero"])
    ws.cell(row=r, column=col_inicio + 2, value=fila["# Clientes"])

    # Formato de moneda para Dinero
    ws.cell(row=r, column=col_inicio + 1).number_format = '"$"#,##0'
    # Formato entero para # Clientes
    ws.cell(row=r, column=col_inicio + 2).number_format = "0"

wb.save(archivo_salida)
print("Tabla escrita correctamente.")


##
## RENOVACIONES
##
#  Cargar 
df_renovaciones = pd.read_excel(file, sheet_name="Renovaciones", dtype=str)

#  1. Limpiar tipos 
df_renovaciones["FECHA DE PROXIMA RENOVACION"] = pd.to_datetime(
    df_renovaciones["FECHA DE PROXIMA RENOVACION"], errors="coerce", dayfirst=False
)


def limpiar_numero(serie):
    return (
        serie.astype(str)
        .str.replace(r"[^\d.-]", "", regex=True)
        .replace("", np.nan)
        .pipe(pd.to_numeric, errors="coerce")
        .fillna(0)
    )


df_renovaciones["PRECIO_TOTAL_RENOV"] = limpiar_numero(df_renovaciones["PRECIO_TOTAL_RENOV"])
df_renovaciones["CANTIDAD"] = limpiar_numero(df_renovaciones["CANTIDAD"])

#  2. Monto por fila 
df_renovaciones["MONTO"] = df_renovaciones["PRECIO_TOTAL_RENOV"] * df_renovaciones["CANTIDAD"]

#  3. Mes de renovación (Enero–Junio) 
df_renovaciones["MES"] = df_renovaciones["FECHA DE PROXIMA RENOVACION"].dt.month
df_renovaciones = df_renovaciones[df_renovaciones["MES"].between(1, 6)].copy()

mapa_meses = {1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril", 5: "Mayo", 6: "Junio"}
df_renovaciones["MES_NOMBRE"] = df_renovaciones["MES"].map(mapa_meses)

#  4. Tabla: clientes y monto por mes 
planificacion = (
    df_renovaciones.groupby("MES_NOMBRE", sort=False)
    .agg(
        **{
            "Clientes que renuevan": ("IDENTIFICACION", "nunique"),
            "Monto renovación ($)": ("MONTO", "sum"),
        }
    )
    .reindex(["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio"], fill_value=0)
    .reset_index()
    .rename(columns={"MES_NOMBRE": "Mes"})
)

#  5. Top 3 productos 
top3 = (
    df_renovaciones.groupby("DESCRIPCION DEL PRODUCTO", as_index=False)
    .agg(Cantidad=("CANTIDAD", "sum"), Monto=("MONTO", "sum"))
    .sort_values("Cantidad", ascending=False)
    .head(3)
)

#  6. Mostrar por consola 
print("\n" + "=" * 60)
print("PLANIFICACIÓN MENSUAL DE RENOVACIONES (Enero – Junio)")
print("=" * 60)
print(planificacion.to_string(index=False))

print("\n" + "=" * 60)
print("TOP 3 PRODUCTOS MÁS VENDIDOS (Enero – Junio)")
print("=" * 60)
print(top3.to_string(index=False))