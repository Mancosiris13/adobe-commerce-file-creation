import pandas as pd
import json

# === CONFIGURACIÓN ===
EXCEL_FILE = "categories_ulta.xlsx"
# OUTPUT_JSON = "categories_paths.json"

# === CARGA DEL EXCEL ===
df = pd.read_excel(EXCEL_FILE)
df = df.fillna("")

if "Category Path" not in df.columns:
    raise ValueError("El archivo debe contener una columna llamada 'Category Path'.")

# === CONSTRUCCIÓN DEL DICCIONARIO ===
categories_paths = {}
base = "ULTA Root/Comprar"

for path_string in df["Category Path"]:
    parts = path_string.strip().split("/")
    if len(parts) < 1:
        continue  # Evita líneas vacías

    paths = []

    # Desde el path completo hasta detenernos en L2 (primer fragmento)
    for i in range(len(parts), 0, -1):
        sub_path = "/".join(parts[:i])
        paths.append(f"{base}/{sub_path}")
        if i == 1:  # L2 alcanzado → detenernos
            break

    categories_paths[path_string] = paths

# === EXPORTACIÓN A JSON ===
with open(OUTPUT_JSON, "w", encoding="utf-8") as f:
    json.dump(categories_paths, f, indent=2, ensure_ascii=False)

print(f"✅ JSON generado correctamente: {OUTPUT_JSON}")
