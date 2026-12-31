import io
import re
import openpyxl
import pandas as pd
import pdfplumber
import streamlit as st

st.set_page_config(page_title="Extractor Certificado de Origen -> Excel", layout="wide")
st.title("Extractor de Certificado de Origen MERCOSUL a Excel")

convertir_unidades = st.checkbox(
    "Convertir abreviaturas de unidad (UN -> UNIDAD, M -> METRO)", value=True
)

col1, col2 = st.columns(2)
with col1:
    archivo_pdf = st.file_uploader("1. Subí el PDF del Certificado de Origen", type=["pdf"])
with col2:
    archivo_excel = st.file_uploader("2. Subí tu plantilla Excel vacía (opcional)", type=["xlsx"])

def limpiar_numero(txt):
    if not txt:
        return 0.0
    s = re.sub(r"[^\d,\.]", "", str(txt))
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        val = float(s)
        return int(val) if val.is_integer() else val
    except ValueError:
        return txt

def mapear_unidad(u, convertir=True):
    u_clean = u.strip().upper()
    if not convertir:
        return u_clean
    mapa = {
        "UN": "UNIDAD", "UND": "UNIDAD", "M": "METRO",
        "MT": "METRO", "MTS": "METRO", "KG": "KILOGRAMO",
        "PAR": "PAR", "JGO": "JUEGO"
    }
    return mapa.get(u_clean, u_clean)

def extraer_datos_pdf(pdf_bytes, conv_u=True):
    filas_extraidas = []
    ncm_actual = ""

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            # Ignorar marcas de agua gigantes (ej. MODELO)
            page_sin_marca = page.filter(
                lambda obj: obj.get("object_type") != "char" or obj.get("size", 10) < 16
            )

            words = page_sin_marca.extract_words(keep_blank_chars=False, use_text_flow=False)
            w_page = page.width

            # Límites verticales de la tabla central
            y_inicio = 230
            y_fin = 610
            for w in words:
                if "Normas" in w["text"] and w["top"] > 450:
                    y_fin = w["top"] - 5

            palabras_tabla = [
                w for w in words
                if y_inicio <= w["top"] <= y_fin and (w["x0"] / w_page) < 0.80
            ]

            palabras_tabla.sort(key=lambda x: (x["top"], x["x0"]))
            lineas = []
            linea_actual = []
            top_ref = None

            for w in palabras_tabla:
                if top_ref is None or abs(w["top"] - top_ref) <= 5.5:
                    linea_actual.append(w)
                else:
                    lineas.append(sorted(linea_actual, key=lambda x: x["x0"]))
                    linea_actual = [w]
                    top_ref = w["top"]
                if top_ref is None:
                    top_ref = w["top"]
            if linea_actual:
                lineas.append(sorted(linea_actual, key=lambda x: x["x0"]))

            # Estructurar cada renglón detectado
            registros_linea = []
            for lin in lineas:
                col_ncm, col_desc, col_cant, col_val = [], [], [], []
                for w in lin:
                    x_rel = w["x0"] / w_page
                    if 0.08 <= x_rel < 0.21:
                        col_ncm.append(w["text"])
                    elif 0.21 <= x_rel < 0.56:
                        col_desc.append(w["text"])
                    elif 0.56 <= x_rel < 0.70:
                        col_cant.append(w["text"])
                    elif 0.70 <= x_rel < 0.80:
                        col_val.append(w["text"])

                registros_linea.append({
                    "ncm": " ".join(col_ncm).strip(),
                    "desc": " ".join(col_desc).strip(),
                    "cant": " ".join(col_cant).strip(),
                    "val": " ".join(col_val).strip()
                })

            # Recorrer renglones uniendo los que continúan en la línea siguiente
            i = 0
            while i < len(registros_linea):
                reg = registros_linea[i]

                match_ncm = re.search(r"\b\d{4}\.\d{2}\.\d{2}(?:\.\d{3}[A-Z])?\b", reg["ncm"])
                if match_ncm:
                    ncm_actual = match_ncm.group(0)

                desc_combinada = reg["desc"]
                cant_linea = reg["cant"]
                val_linea = reg["val"]

                # Si la descripción termina en "cod" / "cod." o la línea siguiente es continuación
                # (no tiene NCM nuevo, ni cantidad/valor propio, ni es texto genérico de nomenclatura)
                if i + 1 < len(registros_linea):
                    sig = registros_linea[i + 1]
                    termina_en_cod = bool(re.search(r"\bcod\.?$", desc_combinada, re.IGNORECASE))
                    sig_es_continuacion = (
                        not sig["ncm"]
                        and not sig["cant"]
                        and not sig["val"]
                        and sig["desc"] != ""
                        and not re.match(r"^(PARTES|POSIÇÕES|--|Outros|TUBOS|PARAFUSOS|OUTRAS|ACESSÓRIOS|COTOVELOS|CADEADOS|GUARNIÇÕES|APARELHOS|MICROFONES|QUADROS)", sig["desc"], re.IGNORECASE)
                    )
                    if termina_en_cod or (re.search(r"\bcod\.?\b", desc_combinada, re.IGNORECASE) and sig_es_continuacion):
                        desc_combinada = f"{desc_combinada} {sig['desc']}".strip()
                        i += 1  # Consumir la línea siguiente ya unida

                # Buscar cualquier código alfanumérico (letras, números, guiones, barras) después de "cod"
                match_cod = re.search(r"\bcod\.?\s+([A-Za-z0-9\-\/\.]+)", desc_combinada, re.IGNORECASE)
                if match_cod:
                    modelo = match_cod.group(1).strip(".,;:")

                    cantidad, unidad = "", ""
                    match_cu = re.search(r"([\d\.,]+)\s*[-–]?\s*([A-Za-z]+)", cant_linea)
                    if match_cu:
                        cantidad = limpiar_numero(match_cu.group(1))
                        unidad = mapear_unidad(match_cu.group(2), conv_u)

                    monto_fob = limpiar_numero(val_linea) if val_linea else ""

                    filas_extraidas.append({
                        "ITEM": len(filas_extraidas) + 1,
                        "NCM": ncm_actual,
                        "MODELO": modelo,
                        "CANTIDAD": cantidad,
                        "MONTO FOB": monto_fob,
                        "UNIDAD DECLARADA": unidad
                    })

                i += 1

    return pd.DataFrame(filas_extraidas)

if archivo_pdf:
    if st.button("Extraer Datos del PDF", type="primary"):
        with st.spinner("Leyendo páginas del Certificado de Origen..."):
            df_res = extraer_datos_pdf(archivo_pdf.read(), convertir_unidades)

            if df_res.empty:
                st.warning("No se encontraron códigos con 'cod ...' en el PDF.")
            else:
                st.success(f"¡Se extrajeron {len(df_res)} productos correctamente!")

                output = io.BytesIO()
                if archivo_excel:
                    wb = openpyxl.load_workbook(archivo_excel)
                    ws = wb.active
                    headers = [str(cell.value or "").strip().upper() for cell in ws[1]]
                    for idx_fila, row_data in df_res.iterrows():
                        fila_excel = idx_fila + 2
                        for col_name, val in row_data.items():
                            if col_name in headers:
                                col_idx = headers.index(col_name) + 1
                                ws.cell(row=fila_excel, column=col_idx, value=val)
                    wb.save(output)
                else:
                    with pd.ExcelWriter(output, engine="openpyxl") as writer:
                        df_res.to_excel(writer, index=False, sheet_name="Datos_Certificado")

                output.seek(0)

                st.download_button(
                    label="📥 Descargar Excel Completado",
                    data=output,
                    file_name="Certificado_Extraido.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
                st.dataframe(df_res, use_container_width=True)
