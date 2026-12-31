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
    bloques_texto_desc = []
    eventos_ncm = []
    lista_cants = []
    lista_vals = []

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            page_sin_marca = page.filter(
                lambda obj: obj.get("object_type") != "char" or obj.get("size", 10) < 16
            )

            tablas = page_sin_marca.extract_tables()
            tabla_productos = None

            for t in tablas:
                for fila in t:
                    texto_fila = " ".join([str(c or "") for c in fila])
                    if "Denomina" in texto_fila or "Códigos NCM" in texto_fila:
                        tabla_productos = t
                        break
                if tabla_productos:
                    break

            if not tabla_productos:
                continue

            idx_ncm, idx_desc, idx_cant, idx_val = 1, 2, 3, 4
            fila_inicio_datos = 1

            for r_idx, fila in enumerate(tabla_productos):
                celdas = [str(c or "").replace("\n", " ").strip() for c in fila]
                if any("Denomina" in c or "Produtos" in c for c in celdas):
                    fila_inicio_datos = r_idx + 1
                    for c_idx, c_txt in enumerate(celdas):
                        if "NCM" in c_txt:
                            idx_ncm = c_idx
                        elif "Denomina" in c_txt or "Produtos" in c_txt:
                            idx_desc = c_idx
                        elif "Peso" in c_txt or "Quantidade" in c_txt:
                            idx_cant = c_idx
                        elif "Valor" in c_txt:
                            idx_val = c_idx
                    break

            for fila in tabla_productos[fila_inicio_datos:]:
                if len(fila) <= max(idx_ncm, idx_desc, idx_cant, idx_val):
                    continue

                raw_ncm = str(fila[idx_ncm] or "")
                raw_desc = str(fila[idx_desc] or "")
                raw_cant = str(fila[idx_cant] or "")
                raw_val = str(fila[idx_val] or "")

                if "Normas" in raw_desc or "Normas" in raw_ncm or "No. de Ordem" in raw_ncm:
                    break

                desc_celda = " ".join([l.strip() for l in raw_desc.split("\n") if l.strip()])
                if desc_celda:
                    ncms_en_celda = re.findall(r"\b\d{4}\.\d{2}\.\d{2}(?:\.\d{3}[A-Z])?\b", raw_ncm)
                    pos_inicio = sum(len(b) + 1 for b in bloques_texto_desc)
                    if ncms_en_celda:
                        eventos_ncm.append((pos_inicio, ncms_en_celda))
                    bloques_texto_desc.append(desc_celda)

                for lc in raw_cant.split("\n"):
                    mcu = re.search(r"([\d\.,]+)\s*[-–]?\s*([A-Za-z]+)", lc.strip())
                    if mcu:
                        lista_cants.append((limpiar_numero(mcu.group(1)), mapear_unidad(mcu.group(2), conv_u)))

                for lv in raw_val.split("\n"):
                    lv_clean = lv.strip()
                    if re.search(r"\d", lv_clean):
                        lista_vals.append(limpiar_numero(lv_clean))

    texto_completo = " ".join(bloques_texto_desc)
    matches_cod = list(re.finditer(r"\bcod\.?\s+([A-Za-z0-9\-\/\.]+)", texto_completo, re.IGNORECASE))

    filas_extraidas = []
    ncm_actual = ""
    idx_evento = 0

    for idx_m, m in enumerate(matches_cod):
        pos_cod = m.start()

        while idx_evento < len(eventos_ncm) and eventos_ncm[idx_evento][0] <= pos_cod:
            ncms_lista = eventos_ncm[idx_evento][1]
            ncm_actual = ncms_lista[0]
            idx_evento += 1

        if idx_evento > 0 and len(eventos_ncm[idx_evento - 1][1]) > 1:
            ncms_celda = eventos_ncm[idx_evento - 1][1]
            inicio_celda = eventos_ncm[idx_evento - 1][0]
            subtexto_celda = texto_completo[inicio_celda:pos_cod]
            bloques_nom = re.findall(r"(?:OUTRAS OBRAS|TUBOS E PERFIS|PARAFUSOS|ACESSÓRIOS|COTOVELOS|CADEADOS|GUARNIÇÕES|APARELHOS|MICROFONES|QUADROS|POSIÇÕES|PARTES E ACESSÓRIOS)", subtexto_celda)
            if bloques_nom:
                idx_ncm_sub = min(len(bloques_nom) - 1, len(ncms_celda) - 1)
                ncm_actual = ncms_celda[idx_ncm_sub]

        modelo = m.group(1).strip(".,;:")
        cant, unidad = lista_cants[idx_m] if idx_m < len(lista_cants) else ("", "")
        val_fob = lista_vals[idx_m] if idx_m < len(lista_vals) else ""

        filas_extraidas.append({
            "ITEM": idx_m + 1,
            "NCM": ncm_actual,
            "MODELO": modelo,
            "CANTIDAD": cant,
            "MONTO FOB": val_fob,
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
