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
  archivo_pdf = st.file_uploader(
      "1. Subí el PDF del Certificado de Origen", type=["pdf"]
  )
with col2:
  archivo_excel = st.file_uploader(
      "2. Subí tu plantilla Excel vacía (opcional)", type=["xlsx"]
  )

def limpiar_numero(txt):
  if not txt:
    return 0.0
  s = re.sub(r"[^\d,\.]", "", txt)
  if "," in s and "." in s:
    s = (
        s.replace(".", "").replace(",", ".")
        if s.rfind(",") > s.rfind(".")
        else s.replace(",", "")
    )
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
      "UN": "UNIDAD",
      "UND": "UNIDAD",
      "M": "METRO",
      "MT": "METRO",
      "MTS": "METRO",
      "KG": "KILOGRAMO",
      "PAR": "PAR",
      "JGO": "JUEGO",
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

      palabras_tabla = [
          w
          for w in words
          if y_inicio <= w["top"] <= y_fin and w["text"] != "MODELO"
      ]

      ncms_pagina = []
      desc_words = []
      cant_words = []
      val_words = []

      for w in palabras_tabla:
        x_rel = w["x0"] / w_page
        if 0.10 <= x_rel < 0.20:
          ncms_pagina.append(w)
        elif 0.20 <= x_rel < 0.56:
          desc_words.append(w)
        elif 0.56 <= x_rel < 0.70:
          cant_words.append(w)
        elif 0.70 <= x_rel < 0.82:
          val_words.append(w)

      desc_words.sort(key=lambda x: (round(x["top"] / 4), x["x0"]))
      lineas_desc = []
      lin_act = []
      top_ref = None
      for w in desc_words:
        if top_ref is None or abs(w["top"] - top_ref) <= 4.5:
          lin_act.append(w)
          if top_ref is None:
            top_ref = w["top"]
        else:
          lineas_desc.append(sorted(lin_act, key=lambda x: x["x0"]))
          lin_act = [w]
          top_ref = w["top"]
      if lin_act:
        lineas_desc.append(sorted(lin_act, key=lambda x: x["x0"]))

      ncms_validas = []
      for w in sorted(ncms_pagina, key=lambda x: x["top"]):
        m = re.search(r"\b\d{4}\.\d{2}\.\d{2}(?:\.\d{3}[A-Z])?\b", w["text"])
        if m:
          ncms_validas.append((w["top"], m.group(0)))

      for lin in lineas_desc:
        y_linea = sum(w["top"] for w in lin) / len(lin)
        txt_desc = " ".join(w["text"] for w in lin).strip()

        for y_ncm, cod_ncm in ncms_validas:
          if y_ncm <= y_linea + 6:
            ncm_actual = cod_ncm

        match_cod = re.search(
            r"\bcod\.?\s*([A-Za-z0-9\-\.]+)", txt_desc, re.IGNORECASE
        )
        if match_cod:
          modelo = match_cod.group(1).strip()

          c_cercanas = sorted(
              [w for w in cant_words if abs(w["top"] - y_linea) <= 10],
              key=lambda x: x["x0"],
          )
          v_cercanas = sorted(
              [w for w in val_words if abs(w["top"] - y_linea) <= 10],
              key=lambda x: x["x0"],
          )

          txt_cant = " ".join(w["text"] for w in c_cercanas).strip()
          txt_val = " ".join(w["text"] for w in v_cercanas).strip()

          cantidad = ""
          unidad = ""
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
              "UNIDAD DECLARADA": unidad,
          })

  return pd.DataFrame(filas_extraidas)
if archivo_pdf:
  if st.button("Extraer Datos del PDF", type="primary"):
    with st.spinner("Leyendo páginas del Certificado de Origen..."):
      df_res = extraer_datos_pdf(archivo_pdf.read(), convertir_unidades)

      if df_res.empty:
        st.warning(
            "No se encontraron códigos con 'cod ...' en el PDF. Verifica que el"
            " archivo no sea una imagen escaneada."
        )
      else:
        st.success(f"¡Se extrajeron {len(df_res)} productos correctamente!")

        # Armar el Excel respetando tu plantilla si la subiste, o creando uno con tus 6 columnas exactas
        output = io.BytesIO()
        if archivo_excel:
          wb = openpyxl.load_workbook(archivo_excel)
          ws = wb.active
          # Buscar encabezados en fila 1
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
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

        st.dataframe(df_res, use_container_width=True)
