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
            # Extraer tablas usando las líneas negras reales del formulario
            tablas = page.extract_tables({
                "vertical_strategy": "lines",
                "horizontal_strategy": "lines",
                "snap_tolerance": 4,
            })

            for tabla in tablas:
                for fila in tabla:
                    if not fila or len(fila) < 5:
                        continue

                    # Limpiar celdas nulas
                    celdas = [str(c or "").strip() for c in fila]
                    texto_fila = " ".join(celdas).upper()

                    # Saltar encabezados o filas de "Normas de Origem" / "Observacoes"
                    if "DENOMINA" in texto_fila or "NORMAS DE ORIGEM" in texto_fila or "OBSERVACOES" in texto_fila:
                        continue

                    # Identificar columna NCM (suele ser índice 1) y columna Denominaciones (índice 2)
                    # Buscamos dinámicamente por contenido para evitar columnas vacías intermedias
                    col_ncm_txt = ""
                    col_desc_txt = ""
                    col_cant_txt = ""
                    col_val_txt = ""

                    # En la tabla de 6 columnas: [0]=Orden, [1]=NCM, [2]=Denominaciones, [3]=Cant, [4]=Valor, [5]=DJO
                    if len(celdas) >= 6:
                        col_ncm_txt = celdas[1]
                        col_desc_txt = celdas[2]
                        col_cant_txt = celdas[3]
                        col_val_txt = celdas[4]
                    elif len(celdas) == 5:
                        col_ncm_txt = celdas[0]
                        col_desc_txt = celdas[1]
                        col_cant_txt = celdas[2]
                        col_val_txt = celdas[3]

                    # Actualizar NCM si aparece en esta celda
                    m_ncm = re.search(r"\b\d{4}\.\d{2}\.\d{2}(?:\.\d{3}[A-Z])?\b", col_ncm_txt)
                    if m_ncm:
                        ncm_actual = m_ncm.group(0)

                    # Quitar la marca de agua "MODELO" si quedó pegada en la descripción
                    lineas_desc = [
                        l.strip() for l in col_desc_txt.split("\n")
                        if l.strip() and l.strip().upper() != "MODELO"
                    ]
                    lineas_cant = [
                        l.strip() for l in col_cant_txt.split("\n")
                        if l.strip() and l.strip().upper() != "MODELO"
                    ]
                    lineas_val = [
                        l.strip() for l in col_val_txt.split("\n")
                        if l.strip() and l.strip().upper() != "MODELO"
                    ]

                    # Filtrar solo las líneas de descripción que tienen "cod XXXXX"
                    codigos_en_celda = []
                    for l in lineas_desc:
                        m_cod = re.search(r"\bcod\.?\s*([A-Za-z0-9\-\.]+)", l, re.IGNORECASE)
                        if m_cod:
                            codigos_en_celda.append(m_cod.group(1).strip())

                    if not codigos_en_celda:
                        continue

                    # Emparejar cada código encontrado en la celda con su cantidad y valor correspondiente
                    for i, modelo in enumerate(codigos_en_celda):
                        txt_c = lineas_cant[i] if i < len(lineas_cant) else (lineas_cant[-1] if lineas_cant else "")
                        txt_v = lineas_val[i] if i < len(lineas_val) else (lineas_val[-1] if lineas_val else "")

                        cantidad = ""
                        unidad = ""
                        m_cu = re.search(r"([\d\.,]+)\s*[-–]?\s*([A-Za-z]+)", txt_c)
                        if m_cu:
                            cantidad = limpiar_numero(m_cu.group(1))
                            unidad = mapear_unidad(m_cu.group(2), conv_u)

                        monto_fob = limpiar_numero(txt_v) if txt_v else ""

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
        with st.spinner("Leyendo celdas del Certificado de Origen..."):
            df_res = extraer_datos_pdf(archivo_pdf.read(), convertir_unidades)

            if df_res.empty:
                st.warning("No se encontraron productos con 'cod ...' en las tablas del PDF.")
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
