import streamlit as st
import pandas as pd
import io
import re
import requests
from datetime import datetime
from zoneinfo import ZoneInfo
from PIL import Image
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as OpenpyxlImage
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle
import gspread

# --- CONFIGURACIÓN DE PÁGINA ---
st.set_page_config(
    page_title="Reporte Diario - Movilidad",
    page_icon="🚖",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# --- ESTILOS PERSONALIZADOS (AZUL MARINO) ---
st.markdown("""
    <style>
    .stApp {
        background-color: #0B132B;
        color: #FFFFFF;
    }
    .header-banner {
        background-color: #1C2541;
        padding: 15px 20px;
        border-radius: 8px;
        border-left: 6px solid #3A86FF;
        margin-bottom: 20px;
    }
    .header-title {
        color: #FFFFFF;
        font-size: 26px;
        font-weight: bold;
        margin: 0;
    }
    .header-subtitle {
        color: #A0C4FF;
        font-size: 14px;
        margin: 0;
    }
    div.stButton > button {
        background-color: #1D3557;
        color: white;
        border: 1px solid #457B9D;
        border-radius: 6px;
        font-weight: bold;
        width: 100%;
    }
    div.stButton > button:hover {
        background-color: #3A86FF;
        color: white;
        border-color: #FFFFFF;
    }
    .metric-box {
        background-color: #1C2541;
        padding: 12px;
        border-radius: 6px;
        border: 1px solid #3A506B;
        text-align: center;
    }
    .metric-label {
        font-size: 12px;
        color: #A0C4FF;
        text-transform: uppercase;
    }
    .metric-value {
        font-size: 20px;
        font-weight: bold;
        color: #FFFFFF;
    }
    </style>
""", unsafe_allow_html=True)

# --- ENCABEZADO ---
st.markdown("""
    <div class="header-banner">
        <p class="header-title">🚖 REPORTE DIARIO DE PRODUCCIÓN</p>
        <p class="header-subtitle">Control de Carreras, Liquidación, Gastos y Evidencias</p>
    </div>
""", unsafe_allow_html=True)

# --- ZONA HORARIA LIMA ---
lima_tz = ZoneInfo("America/Lima")
ahora_lima = datetime.now(lima_tz)

def organizar_detalle_para_formato(df_viajes):
    cols = {
        ("CABIFY", "EFECTIVO"): [], ("CABIFY", "TARJETA"): [],
        ("UBER", "EFECTIVO"): [], ("UBER", "TARJETA"): [],
        ("YANGO", "EFECTIVO"): [], ("YANGO", "TARJETA"): [],
        ("OTROS", "EFECTIVO"): [], ("OTROS", "TARJETA"): []
    }
    apps = ["CABIFY", "UBER", "YANGO", "OTROS"]
    for _, row in df_viajes.iterrows():
        for app in apps:
            monto = row.get(f"{app}_MONTO")
            metodo = row.get(f"{app}_PAGO", "Efectivo")
            if pd.notna(monto) and float(monto) > 0:
                tipo_col = "TARJETA" if metodo == "Tarjeta" else "EFECTIVO"
                cols[(app, tipo_col)].append(float(monto))
    return cols

def construir_matriz_formato(datos_cab, resumen_apps, liquidacion, gastos, df_viajes):
    matriz = [["" for _ in range(11)] for _ in range(22)]

    # Fila 1 (índice 0)
    matriz[0][0] = f"NOMBRE: {datos_cab['nombre']}"
    matriz[0][3] = "REPORTE DIARIO"
    matriz[0][9] = f"FECHA: {datos_cab['fecha']}"

    # Fila 2 (índice 1)
    headers_sup = ["APP", "EFECTIVO", "TARJETA", "TURNO", "KM INGRESO", "KM SALIDA", "KM RECORRIDO", "H/INGRESO", "H/SALIDA", "", ""]
    matriz[1] = headers_sup

    # Fila 3 (índice 2)
    matriz[2][0] = "CABIFY"
    matriz[2][1] = resumen_apps["CABIFY"]["EFECTIVO"]
    matriz[2][2] = resumen_apps["CABIFY"]["TARJETA"]
    matriz[2][3] = datos_cab["turno"]
    matriz[2][4] = datos_cab["km_ingreso"]
    matriz[2][5] = datos_cab["km_salida"]
    matriz[2][6] = datos_cab["km_recorrido"]
    matriz[2][7] = datos_cab["h_ingreso"]
    matriz[2][8] = datos_cab["h_salida"]

    # Filas 4-7 (índices 3-6)
    apps_orden = ["UBER", "YANGO", "OTROS", "TOTAL"]
    for idx, app in enumerate(apps_orden, start=3):
        matriz[idx][0] = app
        matriz[idx][1] = resumen_apps[app]["EFECTIVO"]
        matriz[idx][2] = resumen_apps[app]["TARJETA"]

    # Bloque Liquidación
    matriz[3][3] = "EFECTIVO TOTAL"
    matriz[3][5] = "YAPE"
    matriz[3][8] = "EFECTIVO NETO"

    matriz[4][3] = liquidacion["efectivo_total"]
    matriz[4][5] = liquidacion["yape"]
    matriz[4][8] = liquidacion["efectivo_neto"]

    # Fila 8 (índice 7)
    matriz[7][0] = "PRODUCCIÓN DEL DÍA"
    matriz[7][3] = "CABIFY"
    matriz[7][5] = "UBER"
    matriz[7][7] = "YANGO"
    matriz[7][9] = "OTROS"

    # Fila 9 (índice 8)
    for idx in range(8):
        matriz[8][3 + idx] = "EFECTIVO" if idx % 2 == 0 else "TARJETA"

    # Gastos (Filas 9 a 22 -> índices 8 a 21)
    items_gastos = [
        ("CAJA", gastos["caja"]),
        ("GASOLINA", gastos["gasolina"]),
        ("PLACA", gastos["placa"]),
        ("GNV", gastos["gnv"]),
        ("PEAJES", gastos["peajes"]),
        ("AEROPUERTO", gastos["aeropuerto"]),
        ("ADELANTO", gastos["adelanto"]),
    ]
    fila_g = 8
    for label, val in items_gastos:
        matriz[fila_g][0] = label
        matriz[fila_g][1] = val
        fila_g += 2

    # Detalle de carreras (Filas 10 a 22 -> índices 9 a 21)
    detalle_cols = organizar_detalle_para_formato(df_viajes)
    orden_claves = [
        ("CABIFY", "EFECTIVO"), ("CABIFY", "TARJETA"),
        ("UBER", "EFECTIVO"), ("UBER", "TARJETA"),
        ("YANGO", "EFECTIVO"), ("YANGO", "TARJETA"),
        ("OTROS", "EFECTIVO"), ("OTROS", "TARJETA")
    ]
    for r_idx in range(13):
        for c_idx, clave in enumerate(orden_claves):
            lista_montos = detalle_cols[clave]
            if r_idx < len(lista_montos):
                matriz[9 + r_idx][3 + c_idx] = lista_montos[r_idx]

    return matriz

def generar_excel(datos_cab, resumen_apps, liquidacion, gastos, df_viajes, evidencias_files=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Reporte Diario"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4

    matriz = construir_matriz_formato(datos_cab, resumen_apps, liquidacion, gastos, df_viajes)
    for r_idx, fila in enumerate(matriz, start=1):
        for c_idx, val in enumerate(fila, start=1):
            if val != "":
                ws.cell(row=r_idx, column=c_idx, value=val)

    navy_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    sub_fill = PatternFill(start_color="D9E2EC", end_color="D9E2EC", fill_type="solid")
    white_bold = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    title_font = Font(name="Arial", size=14, bold=True, color="FFFFFF")
    bold_font = Font(name="Arial", size=10, bold=True, color="000000")

    thin_side = Side(border_style="thin", color="1B365D")
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align = Alignment(horizontal="left", vertical="center")

    rangos_merge = [
        "A1:C1", "D1:I1", "J1:K1", "I2:K2", "I3:K3",
        "D4:E4", "F4:H4", "I4:K4",
        "D5:E7", "F5:H7", "I5:K7",
        "A8:C8", "D8:E8", "F8:G8", "H8:I8", "J8:K8",
        "B9:C10", "B11:C12", "B13:C14", "B15:C16", "B17:C18", "B19:C20", "B21:C22",
        "A9:A10", "A11:A12", "A13:A14", "A15:A16", "A17:A18", "A19:A20", "A21:A22"
    ]
    for rng in rangos_merge:
        ws.merge_cells(rng)

    ws["A1"].font = bold_font
    ws["A1"].alignment = left_align
    ws["D1"].font = title_font
    ws["D1"].fill = navy_fill
    ws["D1"].alignment = center_align
    ws["J1"].font = bold_font
    ws["J1"].alignment = center_align

    for col_let in ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K"]:
        ws[f"{col_let}2"].font = white_bold
        ws[f"{col_let}2"].fill = navy_fill
        ws[f"{col_let}2"].alignment = center_align
        ws[f"{col_let}8"].font = white_bold
        ws[f"{col_let}8"].fill = navy_fill
        ws[f"{col_let}8"].alignment = center_align

    for r in range(3, 8):
        ws[f"A{r}"].font = bold_font
    for col_let in ["A", "B", "C"]:
        ws[f"{col_let}7"].fill = sub_fill
        ws[f"{col_let}7"].font = bold_font

    for col_let in ["D", "E", "F", "G", "H", "I", "J", "K"]:
        ws[f"{col_let}4"].font = white_bold
        ws[f"{col_let}4"].fill = navy_fill
        ws[f"{col_let}4"].alignment = center_align
        ws[f"{col_let}9"].font = bold_font
        ws[f"{col_let}9"].fill = sub_fill
        ws[f"{col_let}9"].alignment = center_align

    for ref in ["D5", "F5", "I5"]:
        ws[ref].font = Font(name="Arial", size=12, bold=True)
        ws[ref].alignment = center_align

    for r in range(9, 22, 2):
        ws[f"A{r}"].font = bold_font
        ws[f"A{r}"].alignment = left_align
        ws[f"B{r}"].alignment = center_align

    for row in ws.iter_rows(min_row=1, max_row=22, min_col=1, max_col=11):
        for cell in row:
            cell.border = border_all
            if cell.row == 3 and cell.column >= 4:
                cell.alignment = center_align
            if isinstance(cell.value, (int, float)) and not (cell.row == 3 and cell.column in [5, 6, 7]):
                cell.number_format = '#,##0.00'

    anchos = {"A": 15, "B": 12, "C": 12, "D": 12, "E": 12, "F": 12, "G": 12, "H": 12, "I": 12, "J": 12, "K": 12, "L": 3}
    for col_letter, width in anchos.items():
        ws.column_dimensions[col_letter].width = width

    # --- INCRUSTAR EVIDENCIAS A PARTIR DE LA COLUMNA M (igual a la foto) ---
    if evidencias_files:
        col_actual = 13  # Columna M
        for archivo in evidencias_files:
            try:
                archivo.seek(0)
                pil_img = Image.open(archivo)
                if pil_img.mode in ("RGBA", "P"):
                    pil_img = pil_img.convert("RGB")
                # Redimensionar manteniendo proporción a 430px de alto (altura exacta de filas 1-22)
                alto_objetivo = 430
                proporcion = alto_objetivo / float(pil_img.height)
                ancho_objetivo = int(float(pil_img.width) * proporcion)
                pil_img = pil_img.resize((ancho_objetivo, alto_objetivo), Image.Resampling.LANCZOS)

                img_buffer = io.BytesIO()
                pil_img.save(img_buffer, format="JPEG", quality=85)
                img_buffer.seek(0)

                xl_img = OpenpyxlImage(img_buffer)
                col_letra = openpyxl.utils.get_column_letter(col_actual)
                ws.add_image(xl_img, f"{col_letra}1")

                # Calcular cuántas columnas ocupa la foto y dejar 1 columna de espacio
                cols_ocupadas = max(2, int(ancho_objetivo / 85) + 1)
                col_actual += cols_ocupadas
            except Exception:
                pass

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output

def generar_pdf(datos_cab, resumen_apps, liquidacion, gastos, df_viajes):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=landscape(A4), rightMargin=20, leftMargin=20, topMargin=20, bottomMargin=20)
    elements = []

    navy = colors.HexColor("#1B365D")
    light_navy = colors.HexColor("#D9E2EC")

    data = []
    data.append([f"NOMBRE: {datos_cab['nombre']}", "", "", "REPORTE DIARIO", "", "", "", "", "", f"FECHA: {datos_cab['fecha']}", ""])
    data.append(["APP", "EFECTIVO", "TARJETA", "TURNO", "KM INGRESO", "KM SALIDA", "KM RECORRIDO", "H/INGRESO", "H/SALIDA", "", ""])
    data.append([
        "CABIFY", f"{resumen_apps['CABIFY']['EFECTIVO']:.2f}", f"{resumen_apps['CABIFY']['TARJETA']:.2f}",
        datos_cab["turno"], str(datos_cab["km_ingreso"]), str(datos_cab["km_salida"]),
        str(datos_cab["km_recorrido"]), datos_cab["h_ingreso"], datos_cab["h_salida"], "", ""
    ])
    data.append(["UBER", f"{resumen_apps['UBER']['EFECTIVO']:.2f}", f"{resumen_apps['UBER']['TARJETA']:.2f}", "EFECTIVO TOTAL", "", "YAPE", "", "", "EFECTIVO NETO", "", ""])
    data.append(["YANGO", f"{resumen_apps['YANGO']['EFECTIVO']:.2f}", f"{resumen_apps['YANGO']['TARJETA']:.2f}", f"S/ {liquidacion['efectivo_total']:.2f}", "", f"S/ {liquidacion['yape']:.2f}", "", "", f"S/ {liquidacion['efectivo_neto']:.2f}", "", ""])
    data.append(["OTROS", f"{resumen_apps['OTROS']['EFECTIVO']:.2f}", f"{resumen_apps['OTROS']['TARJETA']:.2f}", "", "", "", "", "", "", "", ""])
    data.append(["TOTAL", f"{resumen_apps['TOTAL']['EFECTIVO']:.2f}", f"{resumen_apps['TOTAL']['TARJETA']:.2f}", "", "", "", "", "", "", "", ""])
    data.append(["PRODUCCIÓN DEL DÍA", "", "", "CABIFY", "", "UBER", "", "YANGO", "", "OTROS", ""])
    data.append(["CONCEPTO", "MONTO", "", "EFECTIVO", "TARJETA", "EFECTIVO", "TARJETA", "EFECTIVO", "TARJETA", "EFECTIVO", "TARJETA"])

    lista_gastos = [
        ("CAJA", f"S/ {gastos['caja']:.2f}"),
        ("GASOLINA", f"S/ {gastos['gasolina']:.2f}"),
        ("PLACA", str(gastos['placa'])),
        ("GNV", f"S/ {gastos['gnv']:.2f}"),
        ("PEAJES", f"S/ {gastos['peajes']:.2f}"),
        ("AEROPUERTO", f"S/ {gastos['aeropuerto']:.2f}"),
        ("ADELANTO", f"S/ {gastos['adelanto']:.2f}"),
    ]

    detalle_cols = organizar_detalle_para_formato(df_viajes)
    orden_claves = [
        ("CABIFY", "EFECTIVO"), ("CABIFY", "TARJETA"),
        ("UBER", "EFECTIVO"), ("UBER", "TARJETA"),
        ("YANGO", "EFECTIVO"), ("YANGO", "TARJETA"),
        ("OTROS", "EFECTIVO"), ("OTROS", "TARJETA")
    ]

    for i in range(14):
        g_lbl, g_val = ("", "")
        if i % 2 == 0 and (i // 2) < len(lista_gastos):
            g_lbl, g_val = lista_gastos[i // 2]

        row_viajes = []
        for clave in orden_claves:
            lista_montos = detalle_cols[clave]
            if i < len(lista_montos):
                row_viajes.append(f"{lista_montos[i]:.2f}")
            else:
                row_viajes.append("")

        data.append([g_lbl, g_val, ""] + row_viajes)

    col_widths = [75, 65, 65, 70, 70, 70, 75, 70, 70, 70, 70]
    table = Table(data, colWidths=col_widths)

    style = TableStyle([
        ('GRID', (0, 0), (-1, -1), 0.7, navy),
        ('FONTNAME', (0, 0), (-1, -1), 'Helvetica'),
        ('FONTSIZE', (0, 0), (-1, -1), 8),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),

        ('SPAN', (0, 0), (2, 0)),
        ('SPAN', (3, 0), (8, 0)),
        ('SPAN', (9, 0), (10, 0)),
        ('BACKGROUND', (3, 0), (8, 0), navy),
        ('TEXTCOLOR', (3, 0), (8, 0), colors.white),
        ('FONTSIZE', (3, 0), (8, 0), 12),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),

        ('SPAN', (8, 1), (10, 1)),
        ('SPAN', (8, 2), (10, 2)),
        ('BACKGROUND', (0, 1), (10, 1), navy),
        ('TEXTCOLOR', (0, 1), (10, 1), colors.white),
        ('FONTNAME', (0, 1), (10, 1), 'Helvetica-Bold'),

        ('BACKGROUND', (0, 6), (2, 6), light_navy),
        ('FONTNAME', (0, 6), (2, 6), 'Helvetica-Bold'),

        ('SPAN', (3, 3), (4, 3)),
        ('SPAN', (5, 3), (7, 3)),
        ('SPAN', (8, 3), (10, 3)),
        ('BACKGROUND', (3, 3), (10, 3), navy),
        ('TEXTCOLOR', (3, 3), (10, 3), colors.white),
        ('FONTNAME', (3, 3), (10, 3), 'Helvetica-Bold'),

        ('SPAN', (3, 4), (4, 6)),
        ('SPAN', (5, 4), (7, 6)),
        ('SPAN', (8, 4), (10, 6)),
        ('FONTSIZE', (3, 4), (10, 6), 11),
        ('FONTNAME', (3, 4), (10, 6), 'Helvetica-Bold'),

        ('SPAN', (0, 7), (2, 7)),
        ('SPAN', (3, 7), (4, 7)),
        ('SPAN', (5, 7), (6, 7)),
        ('SPAN', (7, 7), (8, 7)),
        ('SPAN', (9, 7), (10, 7)),
        ('BACKGROUND', (0, 7), (10, 7), navy),
        ('TEXTCOLOR', (0, 7), (10, 7), colors.white),
        ('FONTNAME', (0, 7), (10, 7), 'Helvetica-Bold'),

        ('SPAN', (1, 8), (2, 8)),
        ('BACKGROUND', (0, 8), (10, 8), light_navy),
        ('FONTNAME', (0, 8), (10, 8), 'Helvetica-Bold'),
    ])

    for r in range(9, 23, 2):
        style.add('SPAN', (0, r), (0, r+1))
        style.add('SPAN', (1, r), (2, r+1))
        style.add('FONTNAME', (0, r), (0, r+1), 'Helvetica-Bold')

    table.setStyle(style)
    elements.append(table)
    doc.build(elements)
    buffer.seek(0)
    return buffer

def subir_evidencia_imagen(archivo):
    try:
        archivo.seek(0)
        pil_img = Image.open(archivo)
        if pil_img.mode in ("RGBA", "P"):
            pil_img = pil_img.convert("RGB")
        # Optimizar peso para carga rápida
        pil_img.thumbnail((1200, 1200), Image.Resampling.LANCZOS)
        buf = io.BytesIO()
        pil_img.save(buf, format="JPEG", quality=82)
        buf.seek(0)

        resp = requests.post(
            "https://catbox.moe",
            data={"reqtype": "fileupload"},
            files={"fileToUpload": ("evidencia.jpg", buf, "image/jpeg")},
            timeout=20
        )
        if resp.status_code == 200 and resp.text.startswith("https://"):
            return resp.text.strip()
    except Exception:
        pass
    return None

def extraer_id_sheet(valor_raw):
    valor = str(valor_raw).strip()
    match = re.search(r"/d/([a-zA-Z0-9-_]+)", valor)
    if match:
        return match.group(1)
    return valor

def guardar_en_google_sheets(sheet_id_raw, datos_cab, resumen_apps, liquidacion, gastos, df_viajes, fila_resumen, evidencias_files=None):
    sheet_id = extraer_id_sheet(sheet_id_raw)
    if not sheet_id or "PEGA_AQUI" in sheet_id:
        return False, "⚠️ Reemplaza SHEET_ID en los Secrets de Streamlit por el enlace o ID real de tu Google Sheet."

    try:
        creds_dict = dict(st.secrets["gcp_service_account"])
        client = gspread.service_account_from_dict(creds_dict)
        spreadsheet = client.open_by_key(sheet_id)

        # 1. Crear o actualizar pestaña con el FORMATO VISUAL EXACTO del día
        fecha_limpia = datos_cab["fecha"].replace("/", "-")
        nombre_pestana = f"{fecha_limpia}_{datos_cab['turno']}"[:30]

        total_cols = 12 + (len(evidencias_files) * 4 if evidencias_files else 0)
        try:
            ws_formato = spreadsheet.worksheet(nombre_pestana)
            ws_formato.clear()
            if ws_formato.col_count < total_cols:
                ws_formato.resize(rows=25, cols=total_cols)
        except gspread.exceptions.WorksheetNotFound:
            ws_formato = spreadsheet.add_worksheet(title=nombre_pestana, rows=25, cols=max(12, total_cols))

        matriz = construir_matriz_formato(datos_cab, resumen_apps, liquidacion, gastos, df_viajes)
        ws_formato.update(range_name="A1:K22", values=matriz)

        # Aplicar combinaciones de celdas y diseño Azul Marino en Google Sheets
        navy_bg = {"red": 0.106, "green": 0.212, "blue": 0.365}
        sub_bg = {"red": 0.851, "green": 0.886, "blue": 0.925}
        white_txt = {"red": 1.0, "green": 1.0, "blue": 1.0}
        navy_border = {"style": "SOLID", "width": 1, "color": navy_bg}

        rangos_merge = [
            "A1:C1", "D1:I1", "J1:K1", "I2:K2", "I3:K3",
            "D4:E4", "F4:H4", "I4:K4",
            "D5:E7", "F5:H7", "I5:K7",
            "A8:C8", "D8:E8", "F8:G8", "H8:I8", "J8:K8",
            "B9:C10", "B11:C12", "B13:C14", "B15:C16", "B17:C18", "B19:C20", "B21:C22",
            "A9:A10", "A11:A12", "A13:A14", "A15:A16", "A17:A18", "A19:A20", "A21:A22"
        ]
        for rng in rangos_merge:
            ws_formato.merge_cells(rng)

        ws_formato.format("A1:K22", {
            "horizontalAlignment": "CENTER",
            "verticalAlignment": "MIDDLE",
            "textFormat": {"fontFamily": "Arial", "fontSize": 10},
            "borders": {"top": navy_border, "bottom": navy_border, "left": navy_border, "right": navy_border}
        })
        ws_formato.format("A1:C1", {"horizontalAlignment": "LEFT", "textFormat": {"bold": True}})
        ws_formato.format("J1:K1", {"textFormat": {"bold": True}})
        ws_formato.format("D1:I1", {"backgroundColor": navy_bg, "textFormat": {"foregroundColor": white_txt, "bold": True, "fontSize": 14}})
        ws_formato.format("A2:K2", {"backgroundColor": navy_bg, "textFormat": {"foregroundColor": white_txt, "bold": True}})
        ws_formato.format("D4:K4", {"backgroundColor": navy_bg, "textFormat": {"foregroundColor": white_txt, "bold": True}})
        ws_formato.format("A8:K8", {"backgroundColor": navy_bg, "textFormat": {"foregroundColor": white_txt, "bold": True}})
        ws_formato.format("A7:C7", {"backgroundColor": sub_bg, "textFormat": {"bold": True}})
        ws_formato.format("D9:K9", {"backgroundColor": sub_bg, "textFormat": {"bold": True}})
        ws_formato.format("A3:A7", {"textFormat": {"bold": True}})
        ws_formato.format("A9:A22", {"horizontalAlignment": "LEFT", "textFormat": {"bold": True}})
        ws_formato.format("D5:K7", {"textFormat": {"bold": True, "fontSize": 12}})

        # --- PEGAR EVIDENCIAS A LA DERECHA DEL CUADRO (M1:O22, Q1:S22...) ---
        urls_evidencias = []
        if evidencias_files:
            col_inicio = 13  # Columna M
            for archivo in evidencias_files:
                url_img = subir_evidencia_imagen(archivo)
                if url_img:
                    urls_evidencias.append(url_img)
                    c1_let = openpyxl.utils.get_column_letter(col_inicio)
                    c2_let = openpyxl.utils.get_column_letter(col_inicio + 2)
                    rango_img = f"{c1_let}1:{c2_let}22"
                    ws_formato.merge_cells(rango_img)
                    ws_formato.update(
                        range_name=f"{c1_let}1",
                        values=[[f'=IMAGE("{url_img}")']],
                        value_input_option="USER_ENTERED"
                    )
                    ws_formato.format(rango_img, {
                        "horizontalAlignment": "CENTER",
                        "verticalAlignment": "MIDDLE",
                        "borders": {"top": navy_border, "bottom": navy_border, "left": navy_border, "right": navy_border}
                    })
                    col_inicio += 4  # Deja 1 columna vacía entre cada foto

        # 2. Guardar también una fila resumen en la pestaña "Historial"
        try:
            ws_hist = spreadsheet.worksheet("Historial")
        except gspread.exceptions.WorksheetNotFound:
            ws_hist = spreadsheet.add_worksheet(title="Historial", rows=1000, cols=29)

        if len(ws_hist.get_all_values()) == 0:
            encabezados = [
                "Fecha", "Nombre", "Turno", "Km_Ingreso", "Km_Salida", "Km_Recorrido",
                "H_Ingreso", "H_Salida", "Cabify_Efec", "Cabify_Tarj", "Uber_Efec", "Uber_Tarj",
                "Yango_Efec", "Yango_Tarj", "Otros_Efec", "Otros_Tarj", "Total_Efec", "Total_Tarj",
                "Yape", "Caja", "Gasolina", "Placa", "GNV", "Peajes", "Aeropuerto", "Adelanto",
                "Efectivo_Neto_Entregar", "Timestamp_Lima", "Links_Evidencias"
            ]
            ws_hist.append_row(encabezados)

        fila_con_links = fila_resumen + [" | ".join(urls_evidencias)]
        ws_hist.append_row(fila_con_links)

        msg_extra = f" con {len(urls_evidencias)} evidencia(s) adjunta(s)" if urls_evidencias else ""
        return True, f"✅ Reporte guardado{msg_extra} en la pestaña '{nombre_pestana}' y registrado en 'Historial'."
    except Exception as e:
        return False, f"❌ Error al guardar en Google Sheets: {str(e)}"

# --- INTERFAZ DE USUARIO ---
# 1. DATOS GENERALES Y TURNO
st.subheader("1️⃣ Datos del Turno y Vehículo")
col1, col2, col3, col4 = st.columns(4)
with col1:
    nombre = st.text_input("NOMBRE DEL CONDUCTOR", placeholder="Ej. Juan Pérez")
with col2:
    fecha = st.date_input("FECHA", value=ahora_lima.date())
with col3:
    turno = st.selectbox("TURNO", ["DÍA", "NOCHE", "COMPLETO"])
with col4:
    placa = st.text_input("PLACA", placeholder="Ej. ABC-123")

col_k1, col_k2, col_k3, col_h1, col_h2 = st.columns(5)
with col_k1:
    km_ingreso = st.number_input("KM INGRESO", min_value=0, step=1, value=0)
with col_k2:
    km_salida = st.number_input("KM SALIDA", min_value=0, step=1, value=0)
with col_k3:
    km_recorrido = max(0, km_salida - km_ingreso)
    st.metric("KM RECORRIDO", f"{km_recorrido} km")
with col_h1:
    h_ingreso = st.time_input("H/INGRESO", value=ahora_lima.time())
with col_h2:
    h_salida = st.time_input("H/SALIDA", value=ahora_lima.time())

st.divider()

# 2. REGISTRO DE CARRERAS (MISMO MODELO + PESTAÑA PEQUEÑA AL LADO DEL MONTO)
st.subheader("2️⃣ Detalle de Carreras por Aplicación (Ingresa cada viaje)")
st.caption("Coloca el monto en la columna de la aplicación y elige en la pestaña de al lado si fue Efectivo, Yape o Tarjeta.")

if "df_viajes" not in st.session_state:
    st.session_state.df_viajes = pd.DataFrame({
        "CABIFY_MONTO": [0.0] * 10,
        "CABIFY_PAGO": ["Efectivo"] * 10,
        "UBER_MONTO": [0.0] * 10,
        "UBER_PAGO": ["Efectivo"] * 10,
        "YANGO_MONTO": [0.0] * 10,
        "YANGO_PAGO": ["Efectivo"] * 10,
        "OTROS_MONTO": [0.0] * 10,
        "OTROS_PAGO": ["Efectivo"] * 10,
    })

opciones_pago = ["Efectivo", "Yape", "Tarjeta"]

df_editado = st.data_editor(
    st.session_state.df_viajes,
    num_rows="dynamic",
    use_container_width=True,
    column_config={
        "CABIFY_MONTO": st.column_config.NumberColumn("CABIFY (S/)", min_value=0.0, step=0.10, format="S/ %.2f", default=0.0, width="small"),
        "CABIFY_PAGO": st.column_config.SelectboxColumn("Pago", options=opciones_pago, required=True, default="Efectivo", width="small"),
        "UBER_MONTO": st.column_config.NumberColumn("UBER (S/)", min_value=0.0, step=0.10, format="S/ %.2f", default=0.0, width="small"),
        "UBER_PAGO": st.column_config.SelectboxColumn("Pago", options=opciones_pago, required=True, default="Efectivo", width="small"),
        "YANGO_MONTO": st.column_config.NumberColumn("YANGO (S/)", min_value=0.0, step=0.10, format="S/ %.2f", default=0.0, width="small"),
        "YANGO_PAGO": st.column_config.SelectboxColumn("Pago", options=opciones_pago, required=True, default="Efectivo", width="small"),
        "OTROS_MONTO": st.column_config.NumberColumn("OTROS (S/)", min_value=0.0, step=0.10, format="S/ %.2f", default=0.0, width="small"),
        "OTROS_PAGO": st.column_config.SelectboxColumn("Pago", options=opciones_pago, required=True, default="Efectivo", width="small"),
    }
)

# Cálculos automáticos por App y Método
def sumar_app(app_name, metodos):
    if df_editado.empty:
        return 0.0
    col_m = f"{app_name}_MONTO"
    col_p = f"{app_name}_PAGO"
    filtro = df_editado[df_editado[col_p].isin(metodos)]
    return float(filtro[col_m].fillna(0.0).sum())

cab_ef = sumar_app("CABIFY", ["Efectivo", "Yape"])
cab_tj = sumar_app("CABIFY", ["Tarjeta"])
ube_ef = sumar_app("UBER", ["Efectivo", "Yape"])
ube_tj = sumar_app("UBER", ["Tarjeta"])
yan_ef = sumar_app("YANGO", ["Efectivo", "Yape"])
yan_tj = sumar_app("YANGO", ["Tarjeta"])
otr_ef = sumar_app("OTROS", ["Efectivo", "Yape"])
otr_tj = sumar_app("OTROS", ["Tarjeta"])

tot_ef = cab_ef + ube_ef + yan_ef + otr_ef
tot_tj = cab_tj + ube_tj + yan_tj + otr_tj

yape_carreras = (
    sumar_app("CABIFY", ["Yape"]) +
    sumar_app("UBER", ["Yape"]) +
    sumar_app("YANGO", ["Yape"]) +
    sumar_app("OTROS", ["Yape"])
)

st.divider()

# 3. GASTOS / PRODUCCIÓN DEL DÍA Y LIQUIDACIÓN
col_izq, col_der = st.columns(2)

with col_izq:
    st.subheader("3️⃣ Producción del Día / Gastos")
    g_c1, g_c2 = st.columns(2)
    with g_c1:
        caja = st.number_input("CAJA (Base inicial +)", min_value=0.0, step=1.0, format="%.2f")
        gasolina = st.number_input("GASOLINA (-)", min_value=0.0, step=1.0, format="%.2f")
        gnv = st.number_input("GNV (-)", min_value=0.0, step=1.0, format="%.2f")
    with g_c2:
        peajes = st.number_input("PEAJES (-)", min_value=0.0, step=1.0, format="%.2f")
        aeropuerto = st.number_input("AEROPUERTO (-)", min_value=0.0, step=1.0, format="%.2f")
        adelanto = st.number_input("ADELANTO (-)", min_value=0.0, step=1.0, format="%.2f")

with col_der:
    st.subheader("4️⃣ Resumen y Liquidación")
    resumen_df = pd.DataFrame({
        "APP": ["CABIFY", "UBER", "YANGO", "OTROS", "TOTAL"],
        "EFECTIVO (+YAPE)": [cab_ef, ube_ef, yan_ef, otr_ef, tot_ef],
        "TARJETA": [cab_tj, ube_tj, yan_tj, otr_tj, tot_tj]
    })
    st.dataframe(
        resumen_df.style.format({"EFECTIVO (+YAPE)": "S/ {:.2f}", "TARJETA": "S/ {:.2f}"}),
        use_container_width=True,
        hide_index=True
    )

    yape_extra = st.number_input(
        "YAPE ADICIONAL MANUAL (Si hubo algún Yape fuera de la tabla)",
        min_value=0.0, step=1.0, format="%.2f"
    )
    yape_total = yape_carreras + yape_extra

    total_gastos = gasolina + gnv + peajes + aeropuerto + adelanto
    efectivo_neto = (tot_ef + caja) - (yape_total + total_gastos)

    m1, m2, m3 = st.columns(3)
    with m1:
        st.markdown(f'<div class="metric-box"><div class="metric-label">Efectivo Total Apps</div><div class="metric-value">S/ {tot_ef:.2f}</div></div>', unsafe_allow_html=True)
    with m2:
        st.markdown(f'<div class="metric-box"><div class="metric-label">Total Yape</div><div class="metric-value">S/ {yape_total:.2f}</div></div>', unsafe_allow_html=True)
    with m3:
        st.markdown(f'<div class="metric-box"><div class="metric-label">Efectivo a Entregar</div><div class="metric-value">S/ {efectivo_neto:.2f}</div></div>', unsafe_allow_html=True)

st.divider()

# 5. SUBIR EVIDENCIAS (VOUCHERS GNV, GASOLINA, PEAJES, YAPE)
st.subheader("5️⃣ Evidencias del Turno (Vouchers / Capturas)")
st.caption("Sube las fotos de tus tickets o capturas. Se pegarán automáticamente a la derecha del cuadro en Excel y Google Sheets.")

evidencias_subidas = st.file_uploader(
    "Selecciona o toma fotos de tus evidencias",
    type=["jpg", "jpeg", "png", "webp"],
    accept_multiple_files=True
)

if evidencias_subidas:
    cols_prev = st.columns(min(len(evidencias_subidas), 4))
    for idx, img_file in enumerate(evidencias_subidas):
        with cols_prev[idx % 4]:
            st.image(img_file, caption=f"Evidencia {idx+1}", use_container_width=True)

st.divider()

# --- PREPARAR DATOS PARA EXPORTACIÓN ---
datos_cab = {
    "nombre": nombre.upper(),
    "fecha": fecha.strftime("%d/%m/%Y"),
    "turno": turno,
    "km_ingreso": km_ingreso,
    "km_salida": km_salida,
    "km_recorrido": km_recorrido,
    "h_ingreso": h_ingreso.strftime("%H:%M"),
    "h_salida": h_salida.strftime("%H:%M")
}

resumen_apps = {
    "CABIFY": {"EFECTIVO": cab_ef, "TARJETA": cab_tj},
    "UBER": {"EFECTIVO": ube_ef, "TARJETA": ube_tj},
    "YANGO": {"EFECTIVO": yan_ef, "TARJETA": yan_tj},
    "OTROS": {"EFECTIVO": otr_ef, "TARJETA": otr_tj},
    "TOTAL": {"EFECTIVO": tot_ef, "TARJETA": tot_tj}
}

liquidacion = {
    "efectivo_total": tot_ef,
    "yape": yape_total,
    "efectivo_neto": efectivo_neto
}

gastos = {
    "caja": caja,
    "gasolina": gasolina,
    "placa": placa.upper(),
    "gnv": gnv,
    "peajes": peajes,
    "aeropuerto": aeropuerto,
    "adelanto": adelanto
}

# 6. BOTONES DE DESCARGA Y GUARDADO EN GOOGLE SHEETS
st.subheader("6️⃣ Exportar y Guardar Reporte")
b1, b2, b3 = st.columns(3)

with b1:
    excel_bytes = generar_excel(datos_cab, resumen_apps, liquidacion, gastos, df_editado, evidencias_subidas)
    st.download_button(
        label="📥 Descargar Formato en EXCEL (.xlsx)",
        data=excel_bytes,
        file_name=f"Reporte_Diario_{fecha.strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

with b2:
    pdf_bytes = generar_pdf(datos_cab, resumen_apps, liquidacion, gastos, df_editado)
    st.download_button(
        label="📄 Descargar Formato en PDF (.pdf)",
        data=pdf_bytes,
        file_name=f"Reporte_Diario_{fecha.strftime('%Y%m%d')}.pdf",
        mime="application/pdf"
    )

with b3:
    if st.button("☁️ Guardar en Google Sheets"):
        if "SHEET_ID" in st.secrets and "gcp_service_account" in st.secrets:
            with st.spinner("Subiendo evidencias y guardando formato en Google Sheets..."):
                fila_gs = [
                    datos_cab["fecha"], datos_cab["nombre"], datos_cab["turno"],
                    km_ingreso, km_salida, km_recorrido,
                    datos_cab["h_ingreso"], datos_cab["h_salida"],
                    cab_ef, cab_tj, ube_ef, ube_tj, yan_ef, yan_tj, otr_ef, otr_tj,
                    tot_ef, tot_tj, yape_total, caja, gasolina, gastos["placa"],
                    gnv, peajes, aeropuerto, adelanto, efectivo_neto,
                    ahora_lima.strftime("%Y-%m-%d %H:%M:%S")
                ]
                ok, msg = guardar_en_google_sheets(
                    st.secrets["SHEET_ID"], datos_cab, resumen_apps, liquidacion, gastos, df_editado, fila_gs, evidencias_subidas
                )
                if ok:
                    st.success(msg)
                else:
                    st.error(msg)
        else:
            st.warning("⚠️ Configura 'SHEET_ID' y 'gcp_service_account' en los Secrets de Streamlit para activar el guardado en la nube.")

