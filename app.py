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
    todos_los_renglones = []

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for num_pag, page in enumerate(pdf.pages, start=1):
            # Ignorar marcas de agua gigantes (ej. MODELO)
            page_sin_marca = page.filter(
                lambda obj: obj.get("object_type") != "char" or obj.get("size", 10) < 16
            )

            # Extraer tablas usando los bordes reales del formulario MERCOSUL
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

            # Ubicar el índice exacto de cada columna según el encabezado de la tabla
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

            # Recorrer únicamente las filas internas de esa tabla
            for fila in tabla_productos[fila_inicio_datos:]:
                if len(fila) <= max(idx_ncm, idx_desc, idx_cant, idx_val):
                    continue

                raw_ncm = str(fila[idx_ncm] or "")
                raw_desc = str(fila[idx_desc] or "")
                raw_cant = str(fila[idx_cant] or "")
                raw_val = str(fila[idx_val] or "")

                # Detenerse si llegamos al bloque inferior ("No. de Ordem" / "10. Normas de Origem")
                if "Normas" in raw_desc or "Normas" in raw_ncm or "No. de Ordem" in raw_ncm:
                    break

                lineas_desc = [l.strip() for l in raw_desc.split("\n") if l.strip()]
                lineas_ncm = [l.strip() for l in raw_ncm.split("\n") if l.strip()]
                lineas_cant = [l.strip() for l in raw_cant.split("\n") if l.strip()]
                lineas_val = [l.strip() for l in raw_val.split("\n") if l.strip()]

                # Capturar NCMs presentes en esta celda
                ncms_celda = []
                for ln in lineas_ncm:
                    m = re.search(r"\b\d{4}\.\d{2}\.\d{2}(?:\.\d{3}[A-Z])?\b", ln)
                    if m:
                        ncms_celda.append(m.group(0))

                # Extraer pares (cantidad, unidad) y valores de esta celda
                cants_celda = []
                for lc in lineas_cant:
                    mcu = re.search(r"([\d\.,]+)\s*[-–]?\s*([A-Za-z]+)", lc)
                    if mcu:
                        cants_celda.append((limpiar_numero(mcu.group(1)), mapear_unidad(mcu.group(2), conv_u)))

                vals_celda = []
                for lv in lineas_val:
                    if re.search(r"\d", lv):
                        vals_celda.append(limpiar_numero(lv))

                # Guardar cada renglón de descripción de la celda junto con los datos asociados
                ptr_cant = 0
                ptr_val = 0
                ncm_celda_actual = ncms_celda[0] if ncms_celda else ""

                for idx_l, ld in enumerate(lineas_desc):
                    # Si hay múltiples NCMs en la misma celda, actualizar cuando aparece un bloque de descripción
                    if idx_l > 0 and len(ncms_celda) > 1 and re.match(r"^(PARTES|TUBOS|PARAFUSOS|OUTRAS|ACESSÓRIOS|COTOVELOS|CADEADOS|GUARNIÇÕES|APARELHOS|MICROFONES|QUADROS|POSIÇÕES)", ld, re.IGNORECASE):
                        ncms_celda.pop(0)
                        ncm_celda_actual = ncms_celda[0]

                    tiene_cod_o_cont = bool(re.search(r"\bcod\b", ld, re.IGNORECASE))
                    cant_u = ("", "")
                    val_u = ""

                    if tiene_cod_o_cont:
                        if ptr_cant < len(cants_celda):
                            cant_u = cants_celda[ptr_cant]
                            ptr_cant += 1
                        if ptr_val < len(vals_celda):
                            val_u = vals_celda[ptr_val]
                            ptr_val += 1

                    todos_los_renglones.append({
                        "pag": num_pag,
                        "ncm": ncm_celda_actual,
                        "desc": ld,
                        "cant": cant_u[0],
                        "unidad": cant_u[1],
                        "val": val_u
                    })

    # Unir todos los renglones de la columna descripción en un flujo continuo entre páginas
    ncm_actual = ""
    i = 0
    while i < len(todos_los_renglones):
        reg = todos_los_renglones[i]
        if reg["ncm"]:
            ncm_actual = reg["ncm"]

        desc_combinada = reg["desc"]
        cant_final = reg["cant"]
        unidad_final = reg["unidad"]
        val_final = reg["val"]

        # Si el renglón termina en "cod" o "cod.", unir con el siguiente renglón (incluso si saltó de página)
        if re.search(r"\bcod\.?$", desc_combinada, re.IGNORECASE) and (i + 1 < len(todos_los_renglones)):
            sig = todos_los_renglones[i + 1]
            if sig["ncm"]:
                ncm_actual = sig["ncm"]
            desc_combinada = f"{desc_combinada} {sig['desc']}".strip()
            if cant_final == "" and sig["cant"] != "":
                cant_final = sig["cant"]
                unidad_final = sig["unidad"]
            if val_final == "" and sig["val"] != "":
                val_final = sig["val"]
            i += 1

        # Extraer todos los códigos alfanuméricos después de "cod" o "cod."
        matches_cod = list(re.finditer(r"\bcod\.?\s+([A-Za-z0-9\-\/\.]+)", desc_combinada, re.IGNORECASE))
        if matches_cod:
            for m in matches_cod:
                modelo = m.group(1).strip(".,;:")
                filas_extraidas.append({
                    "ITEM": len(filas_extraidas) + 1,
                    "NCM": ncm_actual,
                    "MODELO": modelo,
                    "CANTIDAD": cant_final,
                    "MONTO FOB": val_final,
                    "UNIDAD DECLARADA": unidad_final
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
