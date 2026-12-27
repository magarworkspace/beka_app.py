import streamlit as st
import pandas as pd
import re
from io import BytesIO
from pypdf import PdfReader
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill

st.set_page_config(page_title="Surtido y Etiquetas Sears", page_icon="👓", layout="wide")

TIENDAS_CONOCIDAS = {
    "00051": "RIO",
    "00052": "DORIANS ENSENADA",
    "00055": "LA PAZ",
    "00057": "CACHANILLA",
    "00059": "CARRUSEL",
    "00103": "UNIVERSIDAD",
    "00104": "SATELITE",
    "00105": "PERISUR",
    "00106": "LINDAVISTA",
    "00107": "COAPA",
    "00109": "GUADALAJARA PLAZA",
    "00112": "C HISTORICO",
    "00114": "WTC",
    "00115": "ECATEPEC",
    "00118": "TEZONTLE",
    "00119": "NEZAHUALCOYOTL",
    "00122": "TIENDA 122",
    "00128": "TIENDA 128",
    "00181": "DORIANS FORJADORES",
    "00202": "GUADALAJARA CENTRO",
    "00206": "TANGAMANGA",
    "00211": "LEON PLAZA",
    "00212": "CULIACAN GALERIAS",
    "00216": "HERMOSILLO GALERIAS MALL",
    "00222": "TORREON",
    "00223": "CHIHUAHUA PLAZA",
    "00226": "GUADALAJARA GALERIAS",
    "00227": "CIUDAD JUAREZ",
    "00231": "AGUASCALIENTES ALTARIA",
    "00235": "TEPIC",
    "00236": "MORELIA LAS AMERICAS",
    "00241": "SAN LUIS PLAZA",
    "00243": "PASEO DURANGO",
    "00245": "CELAYA GALERIAS",
    "00247": "MAZATLAN GALERIAS",
    "00249": "PASEO LOS MOCHIS",
    "00253": "IRAPUATO CIBELES",
    "00258": "TIENDA 258",
    "00301": "SAN LUIS POTOSI CENTRO",
}

def limpiar_nombre_tienda(num_tienda, resto_linea):
    num_pad = str(num_tienda).zfill(5)
    if num_pad in TIENDAS_CONOCIDAS:
        return TIENDAS_CONOCIDAS[num_pad]
    
    texto = resto_linea.strip()
    corte = re.search(r"\b(AV|BLVD|BOULEVARD|CALZ|CALLE|CARR|CARRETERA|ANILLO|PERIFERICO|LOTE|MANZANA|NO\.|NUM|BORDO|CANAL)\b", texto)
    if corte:
        texto = texto[:corte.start()].strip()
    return texto if texto else f"TIENDA {int(num_tienda)}"

def leer_oc_sears(archivo_pdf):
    reader = PdfReader(archivo_pdf)
    oc_num = "SIN_OC"
    division = "000"
    tipo_etiqueta = ""
    
    registros = []
    tienda_num_actual = None
    tienda_nombre_actual = None

    # Ej: BECKY 94755011 LENTE PARA S sin color sin talla 2 UN 107.00 249.00
    patron_item = re.compile(
        r"^(.+?)\s+(\d{7,10})\b.*?\b(\d+)\s+UN\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})"
    )

    for page in reader.pages:
        texto = page.extract_text() or ""
        
        if "ESTO NO ES UN PEDIDO" in texto or "PAQ-PARA: RESUMEN" in texto:
            break

        if oc_num == "SIN_OC":
            # Soporta "0017428370ORDEN DE COMPRA" o "ORDEN DE COMPRA / P.O. NUM: 0017428370"
            m_oc = re.search(r"(\d{7,12})\s*ORDEN DE COMPRA|ORDEN DE COMPRA\s*/\s*P\.O\.\s*NUM:\s*(\d+)", texto)
            if m_oc:
                val = m_oc.group(1) or m_oc.group(2)
                oc_num = str(int(val))

        if division == "000":
            # Soporta "088 PÁGINA PEDIDO" o "DIVISIÓN / DIVISIÓN: 088"
            m_div = re.search(r"\b(\d{3})\s+P[ÁA]GINA PEDIDO|DIVISI[ÓO]N\s*/\s*DIVISI[ÓO]N:\s*(\d+)", texto)
            if m_div:
                val = m_div.group(1) or m_div.group(2)
                division = str(int(val))

        if not tipo_etiqueta:
            m_etiq = re.search(r"TIPO ETIQUETA\s+([A-Z0-9]+)", texto)
            if m_etiq:
                tipo_etiqueta = m_etiq.group(1).strip()

        for linea in texto.split("\n"):
            linea = linea.strip()
            if not linea:
                continue

            # 1. Detectar tienda (soporta "DIRECCION00103PAQ-PARA:", "00122PAQ-PARA:" y "PAQ-PARA: 00103...")
            if "PAQ-PARA:" in linea:
                m_pegado = re.search(r"(\d{5})PAQ-PARA:", linea)
                m_normal = re.search(r"PAQ-PARA:\s*(\d{5})", linea)
                if m_pegado:
                    raw_num = m_pegado.group(1)
                    resto = linea[:m_pegado.start()].strip()
                elif m_normal:
                    raw_num = m_normal.group(1)
                    resto = linea[m_normal.end():].strip()
                else:
                    continue

                tienda_num_actual = int(raw_num)
                tienda_nombre_actual = limpiar_nombre_tienda(raw_num, resto)
                continue

            # 2. Detectar línea de producto
            m_prod = patron_item.search(linea)
            if m_prod and tienda_num_actual is not None:
                estilo = m_prod.group(1).strip()
                cantidad = int(m_prod.group(3))
                registros.append({
                    "TIENDA": tienda_nombre_actual,
                    "NO_TIENDA": tienda_num_actual,
                    "MODELO": estilo,
                    "CANTIDAD": cantidad
                })

    df_raw = pd.DataFrame(registros)
    return {
        "oc": oc_num,
        "division": division,
        "tipo_etiqueta": tipo_etiqueta,
        "df_raw": df_raw
    }

def generar_excel_surtido(info_oc):
    df_raw = info_oc["df_raw"]
    oc = info_oc["oc"]
    division = info_oc["division"]

    tabla = df_raw.pivot_table(
        index=["TIENDA", "NO_TIENDA"],
        columns="MODELO",
        values="CANTIDAD",
        aggfunc="sum",
        fill_value=0
    ).reset_index()

    tabla = tabla.sort_values("NO_TIENDA").reset_index(drop=True)

    modelos = [c for c in tabla.columns if c not in ["TIENDA", "NO_TIENDA"]]
    tabla["TOTAL"] = tabla[modelos].sum(axis=1)

    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        tabla.to_excel(writer, sheet_name="SURTIDO", index=False, startrow=5)
        ws = writer.sheets["SURTIDO"]

        bold = Font(bold=True, size=11)
        header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        thin = Side(border_style="thin", color="000000")
        borde = Border(left=thin, right=thin, top=thin, bottom=thin)

        ws["A2"] = "REMISION"
        ws["B2"] = ""
        ws["A2"].font = bold

        ws["A4"] = f"OC. {oc}"
        ws["A4"].font = bold
        ws["C4"] = f"DIV. {division}"
        ws["C4"].font = bold

        max_col = len(tabla.columns)
        max_row = 6 + len(tabla)

        for col_idx in range(1, max_col + 1):
            celda = ws.cell(row=6, column=col_idx)
            celda.font = bold
            celda.fill = header_fill
            celda.alignment = Alignment(horizontal="center")
            celda.border = borde

        for r in range(7, max_row + 1):
            for c in range(1, max_col + 1):
                celda = ws.cell(row=r, column=c)
                celda.border = borde
                if c >= 3 and c < max_col and celda.value == 0:
                    celda.value = None

        fila_total = max_row + 1
        ws.cell(row=fila_total, column=1, value="TOTAL").font = bold
        for c in range(3, max_col + 1):
            col_letra = ws.cell(row=6, column=c).column_letter
            celda_tot = ws.cell(row=fila_total, column=c)
            celda_tot.value = f"=SUM({col_letra}7:{col_letra}{max_row})"
            celda_tot.font = bold
            celda_tot.border = borde

        ws.column_dimensions["A"].width = 26
        ws.column_dimensions["B"].width = 12
        for c in range(3, max_col + 1):
            col_letra = ws.cell(row=6, column=c).column_letter
            ws.column_dimensions[col_letra].width = 12

    output.seek(0)
    return output, tabla

# --- INTERFAZ STREAMLIT ---
st.title("👓 Paso 1: Lector de Orden de Compra Sears -> Excel de Surtido")

pdf_subido = st.file_uploader("Sube el PDF de la Orden de Compra de Sears", type=["pdf"])

if pdf_subido:
    info = leer_oc_sears(pdf_subido)
    df_raw = info["df_raw"]

    if df_raw.empty:
        st.error("No se pudieron detectar tiendas ni modelos en este PDF.")
    else:
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Orden de Compra", info["oc"])
        c2.metric("División", info["division"])
        c3.metric("Tiendas", df_raw["NO_TIENDA"].nunique())
        c4.metric("Total Piezas", int(df_raw["CANTIDAD"].sum()))

        excel_bytes, tabla_vista = generar_excel_surtido(info)

        st.subheader("Vista previa de la hoja de surtido")
        st.dataframe(tabla_vista, use_container_width=True, hide_index=True)

        st.download_button(
            label=f"📥 Descargar Excel de Surtido (OC_{info['oc']}.xlsx)",
            data=excel_bytes,
            file_name=f"SURTIDO_OC_{info['oc']}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )
