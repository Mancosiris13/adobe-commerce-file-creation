import pandas as pd
import unicodedata
import re
import warnings
from mapping_m033_adobe import property_mapping, attributes_sets, pdp_description_fields_mapping_m033_adobe, filters_attributes_mapping_m033_adobe
from categories_paths import categories_paths_mapping
from openpyxl import load_workbook

from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

import os
import glob



import json

# ---------- Silenciar advertencias ----------
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")


# ---------- LIMPIAR URL KEYS y Meta titles (PUEDE EXPORTARSE DESPUES) ----------
def sanitize_text_for_url(text):
    if not isinstance(text, str):
        return ""

    # 1. Quitar acentos y diacríticos
    text = unicodedata.normalize('NFD', text)
    text = "".join([c for c in text if unicodedata.category(c) != 'Mn'])

    # 2. Convertir a minúsculas y quitar caracteres no deseados
    text = text.lower()
    text = re.sub(r"[^\w\s-]", "", text)  # Solo letras, números, guiones, guiones bajos y espacios

    # 3. Reemplazar " y " con espacio simple
    text = text.replace(" y ", " ")

    # 4. Reemplazar espacios por guiones
    text = re.sub(r"\s+", "-", text)

    # 5. Eliminar múltiples guiones y bordes
    text = re.sub(r"-{2,}", "-", text)
    text = text.strip("-")

    return text

def sanitize_text_for_meta_title(text):
    if not isinstance(text, str):
        return ""

    # Eliminar signos raros pero mantener letras, números y espacios
    text = re.sub(r"[^\w\sáéíóúÁÉÍÓÚñÑ\-]", "", text)

    # Reemplazar múltiples espacios por uno solo
    text = re.sub(r"\s+", " ", text)

    # Eliminar espacios al inicio y final
    return text.strip()

#=============================================================

# ---------- Cargar archivo M033 ----------
# m033_file_path = "M033_alpafar.xlsx"
m033_file_path = "URIAGE.xlsx"

# df_m033 = pd.read_excel(m033_file_path, engine="openpyxl")

df_m033 = pd.read_excel(
    m033_file_path,
    engine="openpyxl",
    dtype={
        "SKU ULTA": str,
        "CODIGO UPC": str
    }
)




# ---------- Reemplazar CATEGORY con valores visibles desde openpyxl ----------
wb = load_workbook(m033_file_path, data_only=True)
ws = wb.active

header = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
if "CATEGORY" in header:
    category_index = header.index("CATEGORY") + 1
    category_column = [row[category_index - 1] for row in ws.iter_rows(min_row=2, values_only=True)]
    df_m033["CATEGORY"] = pd.Series(category_column)
else:
    print("❌ ERROR: No se encontró la columna CATEGORY.")
    df_m033["CATEGORY"] = ""

# ---------- Ordenar productos ----------
if "BRAND" in df_m033.columns and "Functional Name" in df_m033.columns:
    df_m033 = df_m033.sort_values(by=["BRAND", "Functional Name"], ascending=[True, True])

# ---------- Crear DataFrame de salida ----------
output_df = pd.DataFrame()


for adobe_col, source_col in property_mapping.items():
    if "concatenar" in str(source_col).lower():
        parts = []
        for col in ["SUB-BRAND", "FUNCTIONAL NAME", "CLAIM"]:
            if col in df_m033.columns:
                parts.append(df_m033[col].fillna("").astype(str).str.strip())
            else:
                parts.append(pd.Series([""] * len(df_m033)))

        concatenated = pd.Series([
            " ".join(filter(None, [a, b, c])).strip()
            for a, b, c in zip(parts[0], parts[1], parts[2])
        ])
        output_df[adobe_col] = concatenated

    elif adobe_col == "categories":
        output_df[adobe_col] = df_m033["CATEGORY"].fillna("").astype(str).str.strip()

    elif source_col in df_m033.columns:
        if adobe_col in ["short_description" ,"description", "ulta_como_utiliza", "ulta_advertencias", "ulta_ingredientes"]:
            def format_html(val):
                val = str(val).strip()
                if not val:
                    return ""
                if "|" in val:
                    items = [f"<li>{item.strip().capitalize()}</li>" for item in val.split("|") if item.strip()]
                    return f"<ul>{''.join(items)}</ul>"
                else:
                    return f"<p>{val.capitalize()}</p>"
            
            output_df[adobe_col] = df_m033[source_col].fillna("").apply(format_html)

        else:
            output_df[adobe_col] = df_m033[source_col]
    else:
        output_df[adobe_col] = ""


# ---------- Obtencion de rutas y creacion de rutas relativas para SFTP adobe  ----------

output_df["sku_ulta_original"] = df_m033["SKU ULTA"].astype(str).str.strip()


def get_image_paths_sftp(upc, sku):
    # Ruta local base real
    desktop_path = os.path.expanduser("~/Desktop")
    local_root = os.path.join(desktop_path, "Fotos_Ecomm_Resized_1000x1000")

    # Construir patrones de búsqueda tanto para SKU como para UPC
    search_terms = [sku]
    if upc and upc != sku:
        search_terms.append(upc)

    image_files = []
    for term in search_terms:
        pattern = os.path.join(local_root, "**", f"{term}*.*")
        found = glob.glob(pattern, recursive=True)
        image_files.extend(found)

    # Eliminar duplicados
    image_files = list(set(image_files))

    if not image_files:
        return "", "", "", "", f"❌ No se encontraron imágenes para SKU/UPC: {sku} / {upc}"

    base_image_path = ""
    additional_paths = []

    for img_path in sorted(image_files):
        filename = os.path.basename(img_path)
        name, ext = os.path.splitext(filename)

        # Validar extensión
        ext = ext.lower()
        if ext not in [".png", ".jpg", ".jpeg"]:
            continue

        relative_path = os.path.relpath(img_path, local_root)
        sftp_path = os.path.join("/ULTA_PROD", relative_path).replace("\\", "/")

        # Asignar base si coincide exactamente con SKU o UPC
        if name == sku or name == upc:
            base_image_path = sftp_path
        else:
            additional_paths.append(sftp_path)

    return base_image_path, base_image_path, base_image_path, ",".join(additional_paths), ""



base_images = []
small_images = []
thumbnail_images = []
additional_images = []
errores_img = []



for i, row in output_df.iterrows():
    upc = str(row.get("CODIGO UPC", "")).strip()
    sku_ulta_original = str(row.get("sku_ulta_original", "")).strip()

    base, small, thumb, additional, error = get_image_paths_sftp(upc, sku_ulta_original)
    base_images.append(base)
    small_images.append(small)
    thumbnail_images.append(thumb)
    additional_images.append(additional)
    errores_img.append(error)


# ---------- Crear columna related_skus combinando los UPC GOES WELL WITH válidos ----------
related_cols = ["UPC GOES WELL WITH 1", "UPC GOES WELL WITH 2", "UPC GOES WELL WITH 3"]

def combine_related_skus(row):
    values = []
    for col in related_cols:
        if col in df_m033.columns:
            val = str(row[col]).strip()
            if val.isdigit():
                values.append(val)
    return ",".join(values) if values else ""

output_df["related_skus"] = df_m033.apply(combine_related_skus, axis=1)

# ---------- VALORES FIJOS ----------
output_df["store_view_code"] = "storeview_ulta"
output_df["product_type"] = "simple"
output_df["product_websites"] = "website_ulta"
output_df["ulta_politicas_devolucion"] = "<p>Revisa términos y condiciones</p>"
output_df["weight"] = 1
output_df["product_online"] = 1
output_df["tax_class_name"] = "Taxable Goods"
output_df["visibility"] = "Catalog, Search"
output_df["is_returnable"] = "No"
# output_df["price"] = ""
output_df["is_in_stock"] = 1
# output_df["qty"] = 500


output_df["base_image"] = base_images
output_df["small_image"] = small_images
output_df["thumbnail_image"] = thumbnail_images
output_df["additional_images"] = additional_images


# ---------- sku como texto ----------
for col in ["sku", "ulta_codigo_upc"]:
    if col in output_df.columns:
        output_df[col] = output_df[col].astype(str)

# ---------- Reemplazo en 'categories' ----------
# def build_full_category_path(row):
#     base_category = row.get("categories", "")
#     brand = row.get("ulta_marca", "")
    
#     # Mapeo de categoría original si existe
#     mapped_path = ", ".join(categories_paths_mapping[base_category]) if base_category in categories_paths_mapping else base_category
    
#     # Añadir el path de marca si hay marca para BRANDSTORE
#     if pd.notna(brand) and str(brand).strip():
#         brand_path = f"ULTA Root/Marcas/{brand.strip()}"
#         return f"{mapped_path}, {brand_path}"
#     else:
#         return mapped_path

# output_df["categories"] = output_df.apply(build_full_category_path, axis=1)

def clean_text(text):
    if not isinstance(text, str):
        return ""
    text = unicodedata.normalize("NFKC", text)
    text = text.replace("\u00a0", " ")
    return text.strip()

def build_full_category_path(row):
    base_category_raw = row.get("categories", "")
    brand_raw = row.get("ulta_marca", "")

    # Limpiar inputs
    base_category = clean_text(base_category_raw)
    brand = clean_text(brand_raw)

    # Obtener mapeo limpio
    if base_category in categories_paths_mapping:
        mapped = categories_paths_mapping[base_category]
        mapped_clean = [clean_text(path) for path in mapped]
        mapped_path = ",".join(mapped_clean)  # <== sin espacio después de coma
    else:
        mapped_path = base_category

    # Agregar marca primero si existe
    if brand:
        brand_path = f"ULTA Root/Marcas/{brand}"
        full_path = f"{brand_path},{mapped_path}" if mapped_path else brand_path
    else:
        full_path = mapped_path

    # Limpiar espacios dobles accidentales
    full_path = re.sub(r"\s{2,}", " ", full_path)
    return full_path

# Aplicar al DataFrame
output_df["categories"] = output_df.apply(build_full_category_path, axis=1)

# ---------- atributo ULTA <match> ----------
def match_attribute_set(category_value):
    for set_name in attributes_sets:
        if set_name.lower() in category_value.lower():
            return f"ULTA {set_name}"
    return ""

output_df["attribute_set_code"] = output_df["categories"].fillna("").apply(match_attribute_set)

# ---------- Descripciones dinámicas ECOMM con validación de formato HTML ----------
print("📌 Columnas en df_m033:", df_m033.columns.tolist())
print("🔑 Claves disponibles en el mapping:")
for k in pdp_description_fields_mapping_m033_adobe:
    print(f"- {k}")

for idx, row in df_m033.iterrows():
    for i in range(1, 4):
        header_col = f"Cabecera Desc {i} Ecomm"
        desc_col = f"DESCRIPCIÓN ECOMM {i}"

        if header_col in df_m033.columns and desc_col in df_m033.columns:
            header_val = str(row[header_col]).strip()
            description_val = str(row[desc_col]).strip()

            if not header_val:
                print(f"🟡 Vacía fila {idx+2}, CD{i}")
                continue  # Saltar si está vacío

            if header_val in pdp_description_fields_mapping_m033_adobe:
                adobe_field = pdp_description_fields_mapping_m033_adobe[header_val]
                print(f"✅ Match fila {idx+2}, CD{i}: '{header_val}' → '{adobe_field}'")

                if "|" in description_val:
                    items = [f"<li>{item.strip().capitalize()}</li>" for item in description_val.split("|") if item.strip()]
                    formatted = f"<ul>{''.join(items)}</ul>"
                else:
                    formatted = f"<p>{description_val.strip().capitalize()}</p>" if description_val.strip() else ""

                if adobe_field not in output_df.columns:
                    output_df[adobe_field] = ""

                output_df.at[idx, adobe_field] = formatted
            else:
                print(f"⚠️ Sin match fila {idx+2}, CD{i}: '{header_val}'")


# ---------- Poblar columnas de filtros/atributos desde M033 ---------- Usar en la etapa de filtros 
# for adobe_field, m033_cols in filters_attributes_mapping_m033_adobe.items():
#     for idx, row in df_m033.iterrows():
#         written = False
#         for col in m033_cols:
#             if col in df_m033.columns:
#                 value = row[col]
#                 if pd.notna(value) and str(value).strip():
#                     if adobe_field not in output_df.columns:
#                         output_df[adobe_field] = pd.Series([""] * len(df_m033))
#                     output_df.at[idx, adobe_field] = str(value).strip()
#                     written = True
#                     break  # Escribe solo el primer valor válido encontrado
#         if not written and adobe_field not in output_df.columns:
#             # Si ninguna columna tuvo valor, asegúrate de inicializar vacía
#             output_df[adobe_field] = pd.Series([""] * len(df_m033))


# ---------- Insertar productos padre configurables ----------
print("🧩 Agrupando productos por 'name' para crear padres configurables...")

# Leer el archivo JSON desde el mismo directorio
with open("color_variants_by_brand.json", encoding="utf-8") as f:
    color_variant_mapping = json.load(f)

# Almacena los nuevos registros
final_rows = []

# Agrupar por name
grouped = output_df.groupby("name", sort=False)

for name, group in grouped:
    group = group.copy().reset_index(drop=True)

    # Limpiar columna "Tipo de producto"
    group["Tipo de producto"] = group["Tipo de producto"].fillna("").astype(str).str.strip().str.lower()

    # Subgrupo solo con productos "variante"
    group_variante = group[group["Tipo de producto"] == "variante"].copy()
    group_individual = group[group["Tipo de producto"] != "variante"].copy()

    if len(group_variante) >= 2:
        # ✅ Crear producto padre configurable solo con los "variante"
        first_product = group_variante.iloc[0]
        parent_sku = f"{first_product['sku']}-1"
        parent_upc_code = f"{first_product['ulta_codigo_upc']}-1"

        parent_row = first_product.copy()
        parent_row["sku"] = parent_sku
        parent_row["ulta_codigo_upc"] = parent_upc_code
        parent_row["shade_description"] = ""
        parent_row["ulta_descripcion_color"] = ""
        parent_row["product_type"] = "configurable"
        parent_row["price"] = ""
        parent_row["visibility"] = "Catalog, Search"
        parent_row["qty"] = ""
        parent_row["ulta_tamano"] = ""
        parent_row["categories"] = first_product.get("categories", "")
        parent_row["attribute_set_code"] = first_product.get("attribute_set_code", "")
        parent_row["short_description"] = first_product.get("short_description", "")
        parent_row["store_view_code"] = ""

        for col in ["ulta_color", "ulta_tonos_description"]:
            if col in parent_row:
                parent_row[col] = ""

        parent_row["is_configurable_parent"] = True

        # Variaciones
        brand = str(first_product.get("ulta_marca", "")).strip()
        variant_type = str(first_product.get("Variant Type", "")).strip().lower()
        variation_parts = []
        attribute_code = ""
        attribute_label = ""

        if variant_type == "tamaño":
            attribute_code = "ulta_tamano"
            attribute_label = "ULTA Tamaño"
            for _, child in group_variante.iterrows():
                sku = child["sku"]
                value = str(child.get("ulta_tamano", "")).strip()
                if sku and value:
                    variation_parts.append(f"sku={sku},{attribute_code}={value}")
            parent_row["configurable_variation_labels"] = "ulta_tamano = ULTA Tamaño"

        elif brand in color_variant_mapping:
            attribute_code = color_variant_mapping[brand]["attribute_code"]
            attribute_label = color_variant_mapping[brand]["label"]
            for _, child in group_variante.iterrows():
                sku = child["sku"]
                value = str(child.get("Variant SKU Attribute Value", "")).strip()
                if sku and value:
                    variation_parts.append(f"sku={sku},{attribute_code}={value}")
            parent_row["configurable_variation_labels"] = f"{attribute_code} = {attribute_label}"

        parent_row["configurable_variations"] = "|".join(variation_parts)
        final_rows.append(parent_row.to_dict())

        # Agregar los hijos "variante"
        for _, variant_row in group_variante.iterrows():
            variant = variant_row.copy()
            variant["visibility"] = "Not Visible Individually"
            variant["is_configurable_parent"] = False
            variant["is_configurable_child"] = True
            final_rows.append(variant.to_dict())

        # Agregar productos "individual" tal cual
        for _, indiv_row in group_individual.iterrows():
            indiv = indiv_row.copy()
            indiv["is_configurable_parent"] = False
            indiv["is_configurable_child"] = False
            final_rows.append(indiv.to_dict())

    else:
        # Si no hay suficientes "variante" para formar grupo, dejar todo como productos individuales
        for _, row in group.iterrows():
            row = row.copy()
            row["is_configurable_parent"] = False
            row["is_configurable_child"] = False
            final_rows.append(row.to_dict())


# Convertir a DataFrame
output_df = pd.DataFrame(final_rows)


# ---------- Generar url_key y meta_title ----------
def build_url_key(sub_brand, func_name, claim, product_type, visibility, sku, variant_attr):
    parts = [sub_brand, func_name, claim]
    url_base = " ".join([p for p in parts if pd.notna(p) and str(p).strip()])
    url_base = sanitize_text_for_url(url_base)

    if product_type == "configurable" and visibility == "Catalog, Search":
        return f"{url_base}-{sku}"
    elif product_type == "simple" and visibility == "Not Visible Individually":
        return f"{url_base}-{sanitize_text_for_url(str(variant_attr))}-{sku}" if variant_attr else url_base
    return f"{url_base}-{sku}"


def build_meta_title(brand, func_name, claim, product_type, visibility, variant_attr):
    # Partes principales del título
    parts = [brand, func_name, claim]
    clean_parts = [sanitize_text_for_meta_title(p) for p in parts if pd.notna(p) and str(p).strip()]

    # Limpiar y validar variant_attr
    variant_attr_clean = sanitize_text_for_meta_title(variant_attr) if pd.notna(variant_attr) and str(variant_attr).strip() else ""

    # Lógica para producto padre (NO incluye variant_attr)
    if product_type == "configurable" and visibility == "Catalog, Search":
        return f"{' '.join(clean_parts)} | Ulta Beauty MX"

    # Para productos simples (visibles o no visibles)
    if variant_attr_clean:
        return f"{' '.join(clean_parts)} - {variant_attr_clean} | Ulta Beauty MX"
    else:
        return f"{' '.join(clean_parts)} | Ulta Beauty MX"

def build_meta_description(brand, func_name, claim, product_type, visibility, variant_attr):
    # Validar y limpiar entradas
    brand = str(brand).strip() if pd.notna(brand) else ""
    func_name = str(func_name).strip() if pd.notna(func_name) else ""
    variant_attr = str(variant_attr).strip() if pd.notna(variant_attr) else ""
    claim = str(claim).strip() if pd.notna(claim) else ""

    # Armar "Descubre FUNCTIONAL NAME + VARIANTE de BRAND en Ulta."
    desc_parts = []
    if func_name:
        desc_parts.append(func_name)
    if variant_attr:
        desc_parts.append(variant_attr)

    first_sentence = "Descubre"
    if desc_parts:
        first_sentence += " " + " ".join(desc_parts)
    if brand:
        first_sentence += f" de {brand}"
    first_sentence += " en Ulta."

    # Segunda parte: "Perfecto para CLAIM"
    second_sentence = f" Perfecto para {claim}." if claim else ""

    return (first_sentence + second_sentence).strip()




# ---------- Aplicar a output_df ----------
output_df["url_key"] = output_df.apply(
    lambda row: build_url_key(
        row.get("ulta_sub_marca", ""),
        row.get("FUNCTIONAL NAME", ""),
        row.get("ulta_claim", ""),
        row.get("product_type", ""),
        row.get("visibility", ""),
        row.get("sku", ""),
        row.get("Variant SKU Attribute Value", "")
    ),
    axis=1
)

output_df["meta_title"] = output_df.apply(
    lambda row: build_meta_title(
        row.get("ulta_marca", ""),
        row.get("FUNCTIONAL NAME", ""),
        row.get("ulta_claim", ""),
        row.get("product_type", ""),
        row.get("visibility", ""),
        row.get("Variant SKU Attribute Value","")
    ),
    axis=1
)


output_df["meta_description"] = output_df.apply(
    lambda row: build_meta_description(
        row.get("ulta_marca", ""),
        row.get("FUNCTIONAL NAME", ""),
        row.get("ulta_claim", ""),
        row.get("product_type", ""),
        row.get("visibility", ""),
        row.get("Variant SKU Attribute Value","")
    ),
    axis=1
)
# Leer el archivo JSON desde el mismo directorio
with open("color_variants_by_brand.json", encoding="utf-8") as f:
    color_variants_by_brand = json.load(f)

# Asegurar que Variant Type es string antes de filtrar
variant_type_series = output_df["Variant Type"].fillna("").astype(str).str.strip().str.lower()

# Identificar marcas con Variant Type = Color y que existan en el JSON
brands_with_color_variants = set(
    output_df.loc[variant_type_series == "color", "ulta_marca"].dropna()
).intersection(color_variants_by_brand.keys())

# Crear columnas solo para las marcas que cumplen la condición
for brand in brands_with_color_variants:
    attr_col = color_variants_by_brand[brand]["attribute_code"]
    if attr_col not in output_df.columns:
        output_df[attr_col] = ""

# Llenar columnas solo para hijos (productos simples, no visibles individualmente)
for idx, row in output_df.iterrows():
    brand = str(row.get("ulta_marca", "")).strip()
    variant_type = str(row.get("Variant Type", "")).strip().lower()
    variant_value = str(row.get("Variant SKU Attribute Value", "")).strip()
    product_type = row.get("product_type", "").strip().lower()
    visibility = row.get("visibility", "").strip()

    if (
        brand in brands_with_color_variants and
        variant_type == "color" and
        product_type == "simple" and
        visibility == "Not Visible Individually" and
        variant_value
    ):
        attr_col = color_variants_by_brand[brand]["attribute_code"]
        output_df.at[idx, attr_col] = variant_value


# ---------- Eliminar columnas innecesarias ----------
columns_to_drop = ["Variant Type", "Variant SKU Attribute Value", "FUNCTIONAL NAME","sku_ulta_original"]
output_df = output_df.drop(columns=[col for col in columns_to_drop if col in output_df.columns])


# ---------- Exportar Excel ----------

# Crear carpeta si no existe
output_dir = "archivos_adobe_automatizados_PROD"
os.makedirs(output_dir, exist_ok=True)

# Ruta completa del archivo de salida
output_filename = "URIAGE_PROD.xlsx"
output_path = os.path.join(output_dir, output_filename)

# Exportar el DataFrame
output_df.to_excel(output_path, index=False, engine="openpyxl")


# ---------- Pintar filas de productos padres e hijos ----------
wb = load_workbook(output_path)
ws = wb.active



# Buscar índice de columna del flag
headers = [cell.value for cell in ws[1]]

# Forzar formato texto en columnas sku y ulta_codigo_upc
for col_name in ["sku", "ulta_codigo_upc"]:
    if col_name in headers:
        col_idx = headers.index(col_name) + 1  # índice basado en 1
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            cell = row[col_idx - 1]
            cell.number_format = "@"


# Colores
parent_fill = PatternFill(start_color="CCE5FF", end_color="CCE5FF", fill_type="solid")   # Azul claro
child_fill = PatternFill(start_color="E5FFE5", end_color="E5FFE5", fill_type="solid")     # Verde muy bajito

# Índices de columna
parent_flag_idx = headers.index("is_configurable_parent") + 1 if "is_configurable_parent" in headers else None
child_flag_idx = headers.index("is_configurable_child") + 1 if "is_configurable_child" in headers else None

for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
    is_parent = row[parent_flag_idx - 1].value if parent_flag_idx else False
    is_child = row[child_flag_idx - 1].value if child_flag_idx else False

    if is_parent:
        for cell in row:
            cell.fill = parent_fill
    elif is_child:
        for cell in row:
            cell.fill = child_fill

# Eliminar las columnas de flag (opcional)
if parent_flag_idx:
    ws.delete_cols(parent_flag_idx)
    if child_flag_idx and child_flag_idx > parent_flag_idx:
        child_flag_idx -= 1  # Ajustar índice si la anterior fue eliminada

if child_flag_idx:
    ws.delete_cols(child_flag_idx)

# Guardar cambios
wb.save(output_path)


print("✅ Archivo generado con productos padres resaltados: archivo_para_adobe_commerce.xlsx")
