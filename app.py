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
            # Quitar marca de agua gigante
            page_sin_marca = page.filter(
                lambda obj: obj.get("object_type") != "char" or obj.get("size", 10) < 16
            )
            words = page_sin_marca.extract_words(keep_blank_chars=False, use_text_flow=False)
            w_page = page.width

            y_inicio = 230
            y_fin = 610
            for w in words:
                if "Normas" in w["text"] and w["top"] > 450:
                    y_fin = w["top"] - 5

            palabras_tabla = [
                w for w in words
                if y_inicio <= w["top"] <= y_fin and (w["x0"] / w_page) < 0.80
            ]

            # 1. Detectar todas las NCM de la página con su altura (top)
            ncms_pagina = []
            for w in sorted(palabras_tabla, key=lambda x: x["top"]):
                x_rel = w["x0"] / w_page
                if 0.08 <= x_rel < 0.21:
                    m_ncm = re.search(r"\b\d{4}\.\d{2}\.\d{2}(?:\.\d{3}[A-Z])?\b", w["text"])
                    if m_ncm:
                        ncms_pagina.append((w["top"], m_ncm.group(0)))

            # 2. Agrupar líneas de la columna Descripción + Cantidad + Valor
            palabras_cuerpo = [w for w in palabras_tabla if (w["x0"] / w_page) >= 0.21]
            palabras_cuerpo.sort(key=lambda x: (x["top"], x["x0"]))

            lineas = []
            linea_actual = []
            top_ref = None
            for w in palabras_cuerpo:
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

            # 3. Recorrer cada línea y asignar la NCM correspondiente (tolerando NCM centrada hasta 14 pts más abajo)
            for lin in lineas:
                y_lin = sum(w["top"] for w in lin) / len(lin)

                for y_ncm, cod_ncm in ncms_pagina:
                    if y_ncm <= y_lin + 14:
                        ncm_actual = cod_ncm

                col_desc, col_cant, col_val = [], [], []
                for w in lin:
                    x_rel = w["x0"] / w_page
                    if 0.21 <= x_rel < 0.56:
                        col_desc.append(w["text"])
                    elif 0.56 <= x_rel < 0.70:
                        col_cant.append(w["text"])
                    elif 0.70 <= x_rel < 0.80:
                        col_val.append(w["text"])

                txt_desc = " ".join(col_desc).strip()
                txt_cant = " ".join(col_cant).strip()
                txt_val = " ".join(col_val).strip()

                match_cod = re.search(r"\bcod\.?\s*([A-Za-z0-9\-\.]+)", txt_desc, re.IGNORECASE)
                if match_cod:
                    modelo = match_cod.group(1).strip()

                    cantidad, unidad = "", ""
                    match_cu = re.search(r"([\d\.,]+)\s*[-–]?\s*([A-Za-z]+)", txt_cant)
                    if match_cu:
                        cantidad = limpiar_numero(match_cu.group(1))
                        unidad = mapear_unidad(match_cu.group(2), conv_u)

                    monto_fob = limpiar_numero(txt_val) if txt_val else ""

                    filas_extraidas.append({
                        "ITEM": len(filas_extraidas) + 1,
                        "NCM": ncm_actual,
                        "MODELO": modelo,
                        "CANTIDAD": cantidad,
                        "MONTO FOB": monto_fob,
                        "UNIDAD DECLARADA": unidad
                    })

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
