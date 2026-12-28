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
            words = page.extract_words(keep_blank_chars=False, use_text_flow=False)
            w_page = page.width

            y_inicio = 250
            y_fin = 590
            for w in words:
                if "Denomina" in w["text"]:
                    y_inicio = w["bottom"] + 2
                if "Normas" in w["text"] and w["top"] > 400:
                    y_fin = w["top"] - 5

            # Filtrar palabras dentro de la tabla y excluir la columna 11 (DJO, que empieza en x_rel >= 0.80) y marca de agua
            palabras_tabla = [
                w for w in words
                if y_inicio <= w["top"] <= y_fin
                and (w["x0"] / w_page) < 0.80
                and w["text"] != "MODELO"
            ]

            palabras_tabla.sort(key=lambda x: (x["top"], x["x0"]))
            lineas = []
            linea_actual = []
            top_ref = None

            for w in palabras_tabla:
                if top_ref is None or abs(w["top"] - top_ref) <= 6.5:
                    linea_actual.append(w)
                else:
                    lineas.append(sorted(linea_actual, key=lambda x: x["x0"]))
                    linea_actual = [w]
                    top_ref = w["top"]
                if top_ref is None:
                    top_ref = w["top"]
            if linea_actual:
                lineas.append(sorted(linea_actual, key=lambda x: x["x0"]))

            for lin in lineas:
                # Reconstruir texto de la línea entera (columnas 5 a 9)
                texto_linea = " ".join(w["text"] for w in lin).strip()

                # 1. Buscar si hay una NCM en la parte izquierda (x_rel < 0.22)
                txt_izq = " ".join(w["text"] for w in lin if (w["x0"] / w_page) < 0.22)
                m_ncm = re.search(r"\b\d{4}\.\d{2}\.\d{2}(?:\.\d{3}[A-Z])?\b", txt_izq)
                if m_ncm:
                    ncm_actual = m_ncm.group(0)

                # 2. Buscar patrón universal: "cod <MODELO> ... <CANTIDAD> - <UNIDAD> <VALOR>"
                # Tolerante a si la cantidad tiene miles/decimales y si el guion está pegado o separado
                patron_fila = re.search(
                    r"\bcod\.?\s*([A-Za-z0-9\-\.]+).*?(\d[\d\.,]*)\s*[-–]\s*([A-Za-z]+)\s+(\d[\d\.,]*)",
                    texto_linea,
                    re.IGNORECASE
                )

                if patron_fila:
                    modelo = patron_fila.group(1).strip()
                    cantidad = limpiar_numero(patron_fila.group(2))
                    unidad = mapear_unidad(patron_fila.group(3), conv_u)
                    monto_fob = limpiar_numero(patron_fila.group(4))

                    filas_extraidas.append({
                        "ITEM": len(filas_extraidas) + 1,
                        "NCM": ncm_actual,
                        "MODELO": modelo,
                        "CANTIDAD": cantidad,
                        "MONTO FOB": monto_fob,
                        "UNIDAD DECLARADA": unidad
                    })
                else:
                    # Respaldo por si algún producto viene sin cantidad o valor en la misma línea
                    m_cod = re.search(r"\bcod\.?\s*([A-Za-z0-9\-\.]+)", texto_linea, re.IGNORECASE)
                    if m_cod:
                        modelo = m_cod.group(1).strip()
                        m_cu = re.search(r"(\d[\d\.,]*)\s*[-–]\s*([A-Za-z]+)", texto_linea)
                        cantidad = limpiar_numero(m_cu.group(1)) if m_cu else ""
                        unidad = mapear_unidad(m_cu.group(2), conv_u) if m_cu else ""

                        # Buscar el último número de la línea como valor FOB si existe después de la unidad
                        monto_fob = ""
                        if m_cu:
                            resto = texto_linea[m_cu.end():].strip()
                            m_val = re.search(r"(\d[\d\.,]*)", resto)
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
