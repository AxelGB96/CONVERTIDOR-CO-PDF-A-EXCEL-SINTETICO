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
            # layout=True mantiene cada renglón visual exactamente alineado de izquierda a derecha
            texto_pagina = page.extract_text(layout=True) or ""
            lineas = texto_pagina.split("\n")

            en_tabla = False
            for linea in lineas:
                linea_up = linea.upper()

                # Detectar inicio y fin de la tabla de productos en cada página
                if "DENOMINA" in linea_up and ("NCM" in linea_up or "ORDEM" in linea_up):
                    en_tabla = True
                    continue
                if "NORMAS DE ORIGEM" in linea_up:
                    en_tabla = False
                    continue

                if not en_tabla:
                    continue

                # Quitar la columna derecha de DJO (ej. "2124820 - 15/07/26" o "2124820 15/07/26")
                linea_sin_djo = re.sub(r"\b\d{6,9}\s*[-–]?\s*\d{2}/\d{2}/\d{2,4}\b", "", linea)

                # Detectar si aparece una NCM en la parte izquierda de la línea (primeros 35 caracteres)
                inicio_linea = linea_sin_djo[:35]
                m_ncm = re.search(r"\b\d{4}\.\d{2}\.\d{2}(?:\.\d{3}[A-Z])?\b", inicio_linea)
                if m_ncm:
                    ncm_actual = m_ncm.group(0)

                # Buscar "cod <MODELO>" en cualquier parte de la línea (incluso si está pegado a texto)
                m_cod = re.search(r"cod\.?\s*([A-Za-z0-9\-\.]{4,20})", linea_sin_djo, re.IGNORECASE)
                if m_cod:
                    modelo = m_cod.group(1).strip()
                    resto = linea_sin_djo[m_cod.end():]

                    # Buscar Cantidad y Unidad (ej. "41,000 - UN" o "0,400 - M")
                    cantidad, unidad, monto_fob = "", "", ""
                    m_cu = re.search(r"(\d[\d\.,]*)\s*[-–]\s*([A-Za-z]+)", resto)
                    if m_cu:
                        cantidad = limpiar_numero(m_cu.group(1))
                        unidad = mapear_unidad(m_cu.group(2), conv_u)

                        # El valor FOB es el número que sigue inmediatamente después de la unidad
                        despues_unidad = resto[m_cu.end():]
                        m_val = re.search(r"(\d[\d\.,]*)", despues_unidad)
                        if m_val:
                            monto_fob = limpiar_numero(m_val.group(1))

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
