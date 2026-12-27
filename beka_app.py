import streamlit as st
import pandas as pd
import re
from io import BytesIO
from pypdf import PdfReader
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill

st.set_page_config(page_title="Surtido y Etiquetas Sears", page_icon="👓", layout="wide")

# Catálogo base de nombres cortos conocidos para limpiar direcciones largas de Sears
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
    "00301": "SAN LUIS POTOSI CENTRO",
}

def limpiar_nombre_tienda(num_tienda, resto_linea):
    num_pad = num_tienda.zfill(5)
    if num_pad in TIENDAS_CONOCIDAS:
        return TIENDAS_CONOCIDAS[num_pad]
    
    # Si es una tienda nueva que no está en el diccionario, quitamos palabras comunes de calle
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
    en_resumen = False

    # Patrón para detectar la línea de artículo:
    # Ej: BECKY  94755011  LENTE PARA S  sin color  sin talla  2  UN  107.00  249.00
    patron_item = re.compile(
        r"^(.+?)\s+(\d{7,10})\s+.*?\b(?:sin talla|CH|MD|GD|XG|UNICA)\s+(\d+)\s+UN\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})$",
        re.IGNORECASE
    )

    for page in reader.pages:
        texto = page.extract_text() or ""
        
        # Detectar si llegamos a la hoja final de RESUMEN
        if "ESTO NO ES UN PEDIDO" in texto or "PAQ-PARA: RESUMEN" in texto:
            en_resumen = True
            break

        # Extraer cabecera si aún no la tenemos
        if oc_num == "SIN_OC":
            m_oc = re.search(r"ORDEN DE COMPRA\s*/\s*P\.O\.\s*NUM:\s*(\d+)", texto)
            if m_oc:
                oc_num = str(int(m_oc.group(1)))  # Quita ceros a la izquierda (ej. 0017428370 -> 17428370)

        if division == "000":
            m_div = re.search(r"DIVISI[ÓO]N\s*/\s*DIVISI[ÓO]N:\s*(\d+)", texto)
            if m_div:
                division = str(int(m_div.group(1)))

        if not tipo_etiqueta:
            m_etiq = re.search(r"TIPO ETIQUETA\s+([A-Z0-9]+)", texto)
            if m_etiq:
                tipo_etiqueta = m_etiq.group(1).strip()

        for linea in texto.split("\n"):
            linea = linea.strip()
            if not linea:
                continue

            # Detectar cambio de tienda: PAQ-PARA: 00103 UNIVERSIDAD AV UNIVERSIDAD 1000
            m_paq = re.match(r"^PAQ-PARA:\s*(\d+)\s*(.*)$", linea)
            if m_paq:
                raw_num = m_paq.group(1)
                resto = m_paq.group(2)
                tienda_num_actual = int(raw_num)
                tienda_nombre_actual = limpiar_nombre_tienda(raw_num, resto)
                continue

            # Detectar línea de producto
            m_prod = patron_item.match(linea)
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

    # Tabla pivote: filas = (TIENDA, NO_TIENDA), columnas = MODELO
    tabla = df_raw.pivot_table(
        index=["TIENDA", "NO_TIENDA"],
        columns="MODELO",
        values="CANTIDAD",
        aggfunc="sum",
        fill_value=0
    ).reset_index()

    # Ordenar por número de tienda
    tabla = tabla.sort_values("NO_TIENDA").reset_index(drop=True)

    # Columnas de modelos en orden alfabético/graduación
    modelos = [c for c in tabla.columns if c not in ["TIENDA", "NO_TIENDA"]]
    tabla["TOTAL"] = tabla[modelos].sum(axis=1)

    # Crear archivo Excel con formato limpio
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        # Escribir tabla empezando en la fila 6 (índice 5) para dejar espacio a Remisión y OC
        tabla.to_excel(writer, sheet_name="SURTIDO", index=False, startrow=5)
        ws = writer.sheets["SURTIDO"]

        # Estilos
        bold = Font(bold=True, size=11)
        header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        thin = Side(border_style="thin", color="000000")
        borde = Border(left=thin, right=thin, top=thin, bottom=thin)

        # Datos de cabecera (iguales a tu captura)
        ws["A2"] = "REMISION"
        ws["B2"] = ""  # Aquí escriben el número de factura/remisión cuando se facture
        ws["A2"].font = bold

        ws["A4"] = f"OC. {oc}"
        ws["A4"].font = bold
        ws["C4"] = f"DIV. {division}"
        ws["C4"].font = bold

        # Formatear encabezados (Fila 6) y celdas
        max_col = len(tabla.columns)
        max_row = 6 + len(tabla)

        for col_idx in range(1, max_col + 1):
            celda = ws.cell(row=6, column=col_idx)
            celda.font = bold
            celda.fill = header_fill
            celda.alignment = Alignment(horizontal="center")
            celda.border = borde

        # Reemplazar ceros por celdas vacías en modelos para lectura visual limpia (como tu Excel)
        for r in range(7, max_row + 1):
            for c in range(1, max_col + 1):
                celda = ws.cell(row=r, column=c)
                celda.border = borde
                if c >= 3 and c < max_col and celda.value == 0:
                    celda.value = None

        # Fila de Totales abajo
        fila_total = max_row + 1
        ws.cell(row=fila_total, column=1, value="TOTAL").font = bold
        for c in range(3, max_col + 1):
            col_letra = ws.cell(row=6, column=c).column_letter
            celda_tot = ws.cell(row=fila_total, column=c)
            celda_tot.value = f"=SUM({col_letra}7:{col_letra}{max_row})"
            celda_tot.font = bold
            celda_tot.border = borde

        # Ajustar anchos de columna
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
        st.error("No se pudieron detectar tiendas ni modelos en este PDF. Revisa que sea una OC válida.")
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
