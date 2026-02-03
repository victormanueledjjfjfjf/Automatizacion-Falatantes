import pandas as pd
import os

print(">>> INICIANDO CONCILIACIÓN <<<")

RUTA = r"C:\Users\pracaudyum\Desktop\Faltantes Normalizados"

archivos = sorted([
    f for f in os.listdir(RUTA)
    if f.endswith(".xlsx") and not f.startswith("~$")
])

print("Archivos detectados:")
for a in archivos:
    print("-", a)

if len(archivos) < 2:
    print("❌ Se necesitan al menos 2 archivos")
    exit()

archivo_ayer = archivos[-2]
archivo_hoy = archivos[-1]

print(f"\nArchivo AYER: {archivo_ayer}")
print(f"Archivo HOY: {archivo_hoy}")

df_ayer = pd.read_excel(os.path.join(RUTA, archivo_ayer))
df_hoy = pd.read_excel(os.path.join(RUTA, archivo_hoy))

# 🔥 LIMPIAR NOMBRES DE COLUMNAS
df_ayer.columns = df_ayer.columns.str.strip().str.upper()
df_hoy.columns = df_hoy.columns.str.strip().str.upper()

print("\nColumnas AYER:", df_ayer.columns.tolist())
print("Columnas HOY:", df_hoy.columns.tolist())

# 🔍 Validar columna correcta
if "CODIGO_CLIENTE" not in df_ayer.columns or "CODIGO_CLIENTE" not in df_hoy.columns:
    print("\n❌ ERROR: No existe la columna CODIGO_CLIENTE")
    exit()

# 🔧 LIMPIAR CODIGO CLIENTE
def limpiar_codigo(col):
    return (
        col
        .astype(str)
        .str.replace(".0", "", regex=False)
        .str.strip()
    )

df_ayer["CODIGO_CLIENTE"] = limpiar_codigo(df_ayer["CODIGO_CLIENTE"])
df_hoy["CODIGO_CLIENTE"] = limpiar_codigo(df_hoy["CODIGO_CLIENTE"])

# 🔁 COMPARACIÓN
desaparecidos = df_ayer[
    ~df_ayer["CODIGO_CLIENTE"].isin(df_hoy["CODIGO_CLIENTE"])
]

print("\n========= RESULTADO =========\n")

if desaparecidos.empty:
    print("❌ No desapareció ningún cliente")
else:
    print("✅ CLIENTES QUE PAGARON:\n")
    for _, f in desaparecidos.iterrows():
        print(f"- {f['CODIGO_CLIENTE']} | {f['NOMBRE']}")

# 💾 GUARDAR RESULTADO
salida = os.path.join(RUTA, "CLIENTES_QUE_PAGARON.xlsx")
desaparecidos.to_excel(salida, index=False)

print(f"\n📄 Archivo generado: {salida}")
print("\n>>> PROCESO FINALIZADO <<<")
