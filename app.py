import streamlit as st
import io
import os
import json
import zipfile
import sqlite3
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER

st.set_page_config(page_title="Bufete Contable", page_icon="⚖️", layout="wide")

DB_PATH = "historial_bufete.db"

# ==========================================
# 1. BASE DE DATOS SQLITE (HISTÓRICO Y BACKUP)
# ==========================================
def init_db():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('''
        CREATE TABLE IF NOT EXISTS documentos_historial (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            fecha_registro TEXT,
            tipo_documento TEXT,
            cliente_nombre TEXT,
            cedula TEXT,
            destinatario TEXT,
            ingreso_bruto REAL,
            gastos REAL,
            ingreso_neto REAL,
            datos_json TEXT,
            meses_json TEXT,
            archivo_docx BLOB,
            archivo_pdf BLOB,
            archivo_xlsx BLOB
        )
    ''')
    conn.commit()
    conn.close()

def guardar_en_historial(tipo_doc, cliente, cedula, destinatario, bruto, gastos, neto, datos_dict, meses_list, docx_bytes, pdf_bytes, xlsx_bytes):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    fecha_actual = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    c.execute('''
        INSERT INTO documentos_historial (
            fecha_registro, tipo_documento, cliente_nombre, cedula, destinatario,
            ingreso_bruto, gastos, ingreso_neto, datos_json, meses_json,
            archivo_docx, archivo_pdf, archivo_xlsx
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    ''', (
        fecha_actual, tipo_doc, cliente, cedula, destinatario,
        bruto, gastos, neto, json.dumps(datos_dict, ensure_ascii=False), json.dumps(meses_list, ensure_ascii=False),
        docx_bytes, pdf_bytes, xlsx_bytes
    ))
    conn.commit()
    conn.close()

def obtener_historial():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('''
        SELECT id, fecha_registro, tipo_documento, cliente_nombre, cedula, destinatario, ingreso_bruto, gastos, ingreso_neto
        FROM documentos_historial
        ORDER BY id DESC
    ''')
    rows = c.fetchall()
    conn.close()
    return rows

def obtener_archivos_registro(reg_id):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('''
        SELECT cliente_nombre, tipo_documento, archivo_docx, archivo_pdf, archivo_xlsx
        FROM documentos_historial WHERE id = ?
    ''', (reg_id,))
    row = c.fetchone()
    conn.close()
    return row

def generar_backup_zip():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('''
        SELECT id, fecha_registro, tipo_documento, cliente_nombre, cedula, archivo_docx, archivo_pdf, archivo_xlsx
        FROM documentos_historial
    ''')
    registros = c.fetchall()
    conn.close()

    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        if os.path.exists(DB_PATH):
            zf.write(DB_PATH, arcname="historial_bufete.db")
        
        for r in registros:
            reg_id, fecha, tipo, nombre, cedula, b_docx, b_pdf, b_xlsx = r
            safe_name = "".join([ch if ch.isalnum() or ch in (' ', '_', '-') else '_' for ch in nombre]).strip().replace(' ', '_')
            fecha_corta = fecha.split(" ")[0]
            carpeta = f"Documentos/{fecha_corta}_{reg_id}_{safe_name}"
            prefijo = "Constancia" if "Constancia" in tipo else "Certificacion"
            
            if b_docx:
                zf.writestr(f"{carpeta}/{prefijo}_{safe_name}.docx", b_docx)
            if b_pdf:
                zf.writestr(f"{carpeta}/{prefijo}_{safe_name}.pdf", b_pdf)
            if b_xlsx:
                zf.writestr(f"{carpeta}/Hoja_Trabajo_{safe_name}.xlsx", b_xlsx)

    zip_buffer.seek(0)
    return zip_buffer

init_db()

# ==========================================
# 2. GENERADOR HOJA DE TRABAJO EXCEL (.XLSX)
# ==========================================
def generar_hoja_trabajo_excel(datos, meses_data):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Hoja de Trabajo"
    ws.views.sheetView[0].showGridLines = True

    column_widths = {'A': 4, 'B': 14, 'C': 12, 'D': 26, 'E': 26, 'F': 26}
    for col, width in column_widths.items():
        ws.column_dimensions[col].width = width

    font_title = Font(name='Calibri', size=11.5, bold=True)
    font_bold = Font(name='Calibri', size=11.5, bold=True)
    font_regular = Font(name='Calibri', size=11.5, bold=False)
    font_small = Font(name='Calibri', size=10.5, bold=False)
    font_small_bold = Font(name='Calibri', size=10.5, bold=True)

    align_center = Alignment(horizontal='center', vertical='center')
    align_left = Alignment(horizontal='left', vertical='center')
    align_right = Alignment(horizontal='right', vertical='center')

    border_thin = Side(border_style='thin', color='000000')
    border_medium = Side(border_style='medium', color='000000')

    fmt_currency = '_-[$₡-140A]* #,##0.00_-;\\-[$₡-140A]* #,##0.00_-;_-[$₡-140A]* "-"??_-;_-@_-'

    ws.merge_cells('B1:F1')
    ws['B1'] = "Hoja de Trabajo"
    ws['B1'].font = font_title
    ws['B1'].alignment = align_center

    ws.merge_cells('B2:F2')
    nombre = datos.get('nombre_persona') or datos.get('nombre_empresa', '')
    cedula = datos.get('cedula') or datos.get('cedula_juridica', '')
    ws['B2'] = f"{nombre} ced. {cedula}"
    ws['B2'].font = font_title
    ws['B2'].alignment = align_center

    ws.merge_cells('B3:F3')
    ws['B3'] = "Detalles de Ingresos y Egresos Mensuales"
    ws['B3'].font = font_title
    ws['B3'].alignment = align_center

    ws.merge_cells('B4:F4')
    ws['B4'] = "En Colones"
    ws['B4'].font = font_title
    ws['B4'].alignment = align_center

    for col in range(2, 7):
        ws.cell(row=1, column=col).border = Border(top=border_medium)
        ws.cell(row=4, column=col).border = Border(bottom=border_medium)

    ws.merge_cells('B5:C5')
    ws['B5'] = "Mes"
    ws['B5'].font = font_bold
    ws['B5'].alignment = align_center
    ws['B5'].border = Border(top=border_medium, bottom=border_thin)
    ws['C5'].border = Border(top=border_medium, bottom=border_thin)

    tit_actividad = "Ingresos por Servicios" if 'nombre_persona' in datos else "Ingresos por Actividad"
    ws['D5'] = tit_actividad
    ws['D5'].font = font_bold
    ws['D5'].alignment = align_left
    ws['D5'].border = Border(top=border_medium, bottom=border_thin)

    ws['E5'] = "Costos y Gastos Totales"
    ws['E5'].font = font_bold
    ws['E5'].alignment = align_left
    ws['E5'].border = Border(top=border_medium, bottom=border_thin)

    ws['F5'] = "Ingreso Neto"
    ws['F5'].font = font_bold
    ws['F5'].alignment = align_left
    ws['F5'].border = Border(top=border_medium, bottom=border_thin)

    start_row = 6
    num_meses = len(meses_data)

    for i, item in enumerate(meses_data):
        r = start_row + i
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        ws.cell(row=r, column=2, value=item['mes']).font = font_regular
        ws.cell(row=r, column=2).alignment = align_left

        cell_d = ws.cell(row=r, column=4, value=item['ingreso'])
        cell_d.font = font_regular
        cell_d.number_format = fmt_currency
        cell_d.alignment = align_right

        cell_e = ws.cell(row=r, column=5, value=item['gasto'])
        cell_e.font = font_regular
        cell_e.number_format = fmt_currency
        cell_e.alignment = align_right

        cell_f = ws.cell(row=r, column=6, value=f"=+D{r}-E{r}")
        cell_f.font = font_regular
        cell_f.number_format = fmt_currency
        cell_f.alignment = align_right

        for c in range(2, 7):
            ws.cell(row=r, column=c).border = Border(top=border_thin, bottom=border_thin)

    totales_row = start_row + num_meses

    ws.merge_cells(start_row=totales_row, start_column=2, end_row=totales_row, end_column=3)
    ws.cell(row=totales_row, column=2, value="TOTALES").font = font_bold
    ws.cell(row=totales_row, column=2).alignment = align_left

    cell_tot_d = ws.cell(row=totales_row, column=4, value=f"=SUM(D{start_row}:D{totales_row-1})")
    cell_tot_d.font = font_bold
    cell_tot_d.number_format = fmt_currency
    cell_tot_d.alignment = align_right

    cell_tot_e = ws.cell(row=totales_row, column=5, value=f"=SUM(E{start_row}:E{totales_row-1})")
    cell_tot_e.font = font_bold
    cell_tot_e.number_format = fmt_currency
    cell_tot_e.alignment = align_right

    cell_tot_f = ws.cell(row=totales_row, column=6, value=f"=SUM(F{start_row}:F{totales_row-1})")
    cell_tot_f.font = font_bold
    cell_tot_f.number_format = fmt_currency
    cell_tot_f.alignment = align_right

    for c in range(2, 7):
        ws.cell(row=totales_row, column=c).border = Border(top=border_thin, bottom=border_thin)

    r_sub = totales_row + 1
    ws.cell(row=r_sub, column=4, value="INGRESO BRUTO").font = font_bold
    ws.cell(row=r_sub, column=4).alignment = align_center
    ws.cell(row=r_sub, column=4).border = Border(top=border_thin, bottom=border_thin)

    ws.cell(row=r_sub, column=5, value="GASTO NETO").font = font_bold
    ws.cell(row=r_sub, column=5).alignment = align_center
    ws.cell(row=r_sub, column=5).border = Border(top=border_thin, bottom=border_thin)

    r_prom = r_sub + 1
    ws.merge_cells(start_row=r_prom, start_column=2, end_row=r_prom, end_column=3)
    ws.cell(row=r_prom, column=2, value="Promedio mensual").font = font_bold
    ws.cell(row=r_prom, column=2).alignment = align_left

    cell_prom_d = ws.cell(row=r_prom, column=4, value=f"=+D{totales_row}/{num_meses}")
    cell_prom_d.font = font_regular
    cell_prom_d.number_format = fmt_currency
    cell_prom_d.alignment = align_right

    cell_prom_e = ws.cell(row=r_prom, column=5, value=f"=+E{totales_row}/{num_meses}")
    cell_prom_e.font = font_regular
    cell_prom_e.number_format = fmt_currency
    cell_prom_e.alignment = align_right

    for c in range(2, 7):
        ws.cell(row=r_prom, column=c).border = Border(top=border_thin, bottom=border_thin)

    r_neto = r_prom + 2
    ws.merge_cells(start_row=r_neto, start_column=2, end_row=r_neto, end_column=5)
    ws.cell(row=r_neto, column=2, value="Promedio mensual neto").font = font_bold
    ws.cell(row=r_neto, column=2).alignment = align_left

    cell_prom_f = ws.cell(row=r_neto, column=6, value=f"=+F{totales_row}/{num_meses}")
    cell_prom_f.font = font_bold
    cell_prom_f.number_format = fmt_currency
    cell_prom_f.alignment = align_right

    for c in range(2, 6):
        ws.cell(row=r_neto, column=c).border = Border(top=border_thin, bottom=border_medium)
    ws.cell(row=r_neto, column=6).border = Border(top=border_thin, bottom=border_thin)

    r_nota = r_neto + 2
    ws.merge_cells(start_row=r_nota, start_column=2, end_row=r_nota, end_column=6)
    nota_txt = datos.get('nota_gastos', "Los principales gastos están conformados por combustible, utiles de oficina, teléfono y administrativos")
    ws.cell(row=r_nota, column=2, value=nota_txt).font = Font(name='Calibri', size=11, bold=False)

    r_sig = r_nota + 2
    ws.merge_cells(start_row=r_sig, start_column=2, end_row=r_sig, end_column=4)
    ws.cell(row=r_sig, column=2, value=f"Lic. {datos.get('nombre_contador', 'Roy Franklin Esquivel Gonzalez')}").font = font_small_bold
    for c in range(2, 5):
        ws.cell(row=r_sig, column=c).border = Border(top=border_thin)

    r_sig2 = r_sig + 1
    ws.merge_cells(start_row=r_sig2, start_column=2, end_row=r_sig2, end_column=4)
    ws.cell(row=r_sig2, column=2, value="Contador Privado").font = font_small

    r_sig3 = r_sig2 + 1
    ws.merge_cells(start_row=r_sig3, start_column=2, end_row=r_sig3, end_column=4)
    ws.cell(row=r_sig3, column=2, value=f"Carné de Afiliación No.{datos.get('carne_contador', '8788')}").font = font_small

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


# ==========================================
# 3. GENERADORES WORD (.DOCX) Y PDF (.PDF)
# ==========================================
def generar_docx_constancia(datos):
    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)

    p_titulo = doc.add_paragraph()
    run_titulo = p_titulo.add_run("CONSTANCIA DE INGRESOS")
    run_titulo.bold = True
    run_titulo.font.size = Pt(12)
    p_titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

    p_dest = doc.add_paragraph()
    p_dest.add_run("Señores\n").bold = True
    p_dest.add_run(f"{datos['destinatario']}")

    p_cuerpo1 = doc.add_paragraph()
    p_cuerpo1.paragraph_format.line_spacing = 1.15
    p_cuerpo1.add_run(
        f"El suscrito Contador Privado Incorporado hace constar que él señor {datos['nombre_persona']}, "
        f"{datos['cedula']}, {datos['estado_civil']}, lo cual labora en su actividad informal, como "
        f"{datos['detalles_actividad']}, vecino de {datos['direccion']} obtiene ingresos netos por el monto que "
        f"indico más adelante. El señor {datos['apellidos_persona']} se dedica a la actividad Informal sin registros "
        f"en Tributación Directa de {datos['detalles_actividad']} desde hace {datos['tiempo_actividad']}."
    )

    p_cuerpo2 = doc.add_paragraph()
    p_cuerpo2.paragraph_format.line_spacing = 1.15
    p_cuerpo2.add_run(
        f"Con base en la documentación revisada entre ellas; {datos['documentos_revisados']}.\n"
        f"Producto del análisis de la documentación revisada y de acuerdo con la base del mercado en este tipo "
        f"de actividad, HACE CONSTAR que el ingreso neto mensual del señor {datos['nombre_persona']} es en promedio "
        f"de ¢{datos['ingreso_neto']:,.2f} ({datos['ingreso_neto_letras']}) mensuales., como se muestra a continuación:"
    )

    table = doc.add_table(rows=3, cols=2)
    table.alignment = WD_ALIGN_PARAGRAPH.CENTER
    filas = [
        ("INGRESO TOTAL MENSUAL", f"¢ {datos['ingreso_bruto']:,.2f}"),
        ("COSTOS Y GASTOS MENSUALES", f"¢ {datos['gastos']:,.2f}"),
        ("INGRESO PROMEDIO MENSUAL, NETO", f"¢{datos['ingreso_neto']:,.2f}")
    ]
    for i, (concepto, monto) in enumerate(filas):
        row = table.rows[i]
        row.cells[0].paragraphs[0].add_run(concepto).bold = True
        p2 = row.cells[1].paragraphs[0]
        p2.add_run(monto).bold = True
        p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    doc.add_paragraph()

    p_final = doc.add_paragraph()
    p_final.paragraph_format.line_spacing = 1.15
    p_final.add_run(
        f"De la verificación efectuada, el suscrito Contador Privado Incorporado, HACE CONSTAR que los ingresos "
        f"arriba indicados representan lo percibido en promedio mensual por el señor {datos['apellidos_persona']}, "
        f"para el período {datos['periodo']}\n"
        f"Se extiende la presente a solicitud del interesado. Dada en la ciudad de {datos['ciudad_emision']} a los "
        f"{datos['dia_emision']} días del mes de {datos['mes_emision']} del {datos['anio_emision']}."
    )

    doc.add_paragraph()

    p_firma = doc.add_paragraph()
    p_firma.add_run(
        f"Lic {datos['nombre_contador']}\nContador Privado Incorporado\nNúmero de carné {datos['carne_contador']}\n"
        f"Se adhiere timbre según Ley Nº 6614 al original"
    )

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

def generar_pdf_constancia(datos):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=letter, rightMargin=72, leftMargin=72, topMargin=72, bottomMargin=72)
    styles = getSampleStyleSheet()
    style_title = ParagraphStyle('TitleStyle', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=12, alignment=TA_CENTER, spaceAfter=14)
    style_bold = ParagraphStyle('BoldStyle', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=10.5, leading=14)
    style_normal = ParagraphStyle('NormalStyle', parent=styles['Normal'], fontName='Helvetica', fontSize=10.5, leading=14, spaceAfter=10)

    story = [
        Paragraph("CONSTANCIA DE INGRESOS", style_title),
        Paragraph("Señores", style_bold),
        Paragraph(f"{datos['destinatario']}", style_normal),
        Paragraph(
            f"El suscrito Contador Privado Incorporado hace constar que él señor {datos['nombre_persona']}, "
            f"{datos['cedula']}, {datos['estado_civil']}, lo cual labora en su actividad informal, como "
            f"{datos['detalles_actividad']}, vecino de {datos['direccion']} obtiene ingresos netos por el monto que "
            f"indico más adelante. El señor {datos['apellidos_persona']} se dedica a la actividad Informal sin registros "
            f"en Tributación Directa de {datos['detalles_actividad']} desde hace {datos['tiempo_actividad']}.",
            style_normal
        ),
        Paragraph(
            f"Con base en la documentación revisada entre ellas; {datos['documentos_revisados']}.<br/>"
            f"Producto del análisis de la documentación revisada y de acuerdo con la base del mercado en este tipo "
            f"de actividad, HACE CONSTAR que el ingreso neto mensual del señor {datos['nombre_persona']} es en promedio "
            f"de ¢{datos['ingreso_neto']:,.2f} ({datos['ingreso_neto_letras']}) mensuales., como se muestra a continuación:",
            style_normal
        ),
        Spacer(1, 6)
    ]

    t = Table([
        ["INGRESO TOTAL MENSUAL", f"¢ {datos['ingreso_bruto']:,.2f}"],
        ["COSTOS Y GASTOS MENSUALES", f"¢ {datos['gastos']:,.2f}"],
        ["INGRESO PROMEDIO MENSUAL, NETO", f"¢ {datos['ingreso_neto']:,.2f}"]
    ], colWidths=[280, 140])
    t.setStyle(TableStyle([
        ('FONTNAME', (0, 0), (-1, -1), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 10.5),
        ('ALIGN', (0, 0), (0, -1), 'LEFT'),
        ('ALIGN', (1, 0), (1, -1), 'RIGHT'),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
    ]))
    story.append(t)
    story.append(Spacer(1, 12))

    story.append(Paragraph(
        f"De la verificación efectuada, el suscrito Contador Privado Incorporado, HACE CONSTAR que los ingresos "
        f"arriba indicados representan lo percibido en promedio mensual por el señor {datos['apellidos_persona']}, "
        f"para el período {datos['periodo']}<br/>"
        f"Se extiende la presente a solicitud del interesado. Dada en la ciudad de {datos['ciudad_emision']} a los "
        f"{datos['dia_emision']} días del mes de {datos['mes_emision']} del {datos['anio_emision']}.",
        style_normal
    ))
    story.append(Spacer(1, 24))
    story.append(Paragraph(
        f"Lic {datos['nombre_contador']}<br/>"
        f"Contador Privado Incorporado<br/>"
        f"Número de carné {datos['carne_contador']}<br/>"
        f"Se adhiere timbre según Ley Nº 6614 al original",
        style_normal
    ))

    doc.build(story)
    buffer.seek(0)
    return buffer

def generar_docx_certificacion(datos):
    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)

    p_titulo = doc.add_paragraph()
    run_titulo = p_titulo.add_run("CERTIFICACION DE INGRESOS")
    run_titulo.bold = True
    run_titulo.font.size = Pt(12)
    p_titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

    p_dest = doc.add_paragraph()
    p_dest.add_run("Señores\n").bold = True
    p_dest.add_run(f"{datos['destinatario']}")

    p_cuerpo1 = doc.add_paragraph()
    p_cuerpo1.paragraph_format.line_spacing = 1.15
    p_cuerpo1.add_run(
        f"El suscrito Contador Privado Incorporado hace constar que la empresa {datos['nombre_empresa']}, "
        f"cédula jurídica {datos['cedula_juridica']}, con actividad registrada en tributación No {datos['num_actividad']} "
        f"{datos['desc_actividad']} con dirección {datos['direccion']} obtiene ingresos brutos promedio mensual de "
        f"¢{datos['ingreso_bruto']:,.2f} Y Gastos promedios son ¢{datos['gastos']:,.2f} obteniendo Ingresos Netos "
        f"promedios por ¢{datos['ingreso_neto']:,.2f}."
    )

    p_cuerpo2 = doc.add_paragraph()
    p_cuerpo2.paragraph_format.line_spacing = 1.15
    p_cuerpo2.add_run(
        f"La empresa se dedica a la Actividad de {datos['desc_actividad']} desde el {datos['fecha_inicio_actividad']}, "
        f"lo que tiene {datos['tiempo_actividad']} de actividad.\n"
        f"Con base en la documentación revisada de recibos de dinero y estados de cuentas, así como las declaraciones "
        f"de tributación directa, por el cual esta inscrita bajo el régimen {datos['regimen']}. correspondiente al período "
        f"del {datos['periodo_inicio']}. Al {datos['periodo_fin']}."
    )

    p_cuerpo3 = doc.add_paragraph()
    p_cuerpo3.paragraph_format.line_spacing = 1.15
    p_cuerpo3.add_run(
        f"Producto del análisis de la documentación revisada y de acuerdo con el anexo que adjunto sobre los ingresos, "
        f"costos y gastos por cada mes, HACE CONSTAR que el ingreso bruto mensual de la Empresa {datos['nombre_empresa']} "
        f"es en promedio de ¢{datos['ingreso_bruto']:,.2f} ({datos['ingreso_bruto_letras']}), y su ingreso Neto es de "
        f"¢{datos['ingreso_neto']:,.2f} ({datos['ingreso_neto_letras']}) como se muestra a continuación:"
    )

    table = doc.add_table(rows=3, cols=2)
    table.alignment = WD_ALIGN_PARAGRAPH.CENTER
    filas = [
        ("INGRESO PROMEDIO TOTAL MENSUAL", f"¢ {datos['ingreso_bruto']:,.2f}"),
        ("COSTOS Y GASTOS PROMEDIO MENSUALES", f"¢ {datos['gastos']:,.2f}"),
        ("INGRESO PROMEDIO MENSUAL, NETO", f"¢{datos['ingreso_neto']:,.2f}")
    ]
    for i, (concepto, monto) in enumerate(filas):
        row = table.rows[i]
        row.cells[0].paragraphs[0].add_run(concepto).bold = True
        p2 = row.cells[1].paragraphs[0]
        p2.add_run(monto).bold = True
        p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    doc.add_paragraph()

    p_final = doc.add_paragraph()
    p_final.paragraph_format.line_spacing = 1.15
    p_final.add_run(
        f"De la verificación efectuada, el suscrito Contador Privado Incorporado, HACE CONSTAR que los ingresos "
        f"arriba indicados representan lo percibido en promedio mensual por LA EMPRESA {datos['nombre_empresa']}, "
        f"para el período supracitado, el cual se muestra en anexo DE LA HOJA DE TRABAJO.\n"
        f"Se extiende la presente a solicitud del interesado para fines de actualización de datos en cumplimiento "
        f"a la Ley 7786.Dada en la ciudad de {datos['ciudad_emision']}. a los {datos['dia_emision']}. días del mes "
        f"de {datos['mes_emision']} ... del {datos['anio_emision']}."
    )

    doc.add_paragraph()

    p_firma = doc.add_paragraph()
    p_firma.add_run(f"Lic {datos['nombre_contador']}\nContador Privado Incorporado\nNúmero de carné {datos['carne_contador']}")

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

def generar_pdf_certificacion(datos):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=letter, rightMargin=72, leftMargin=72, topMargin=72, bottomMargin=72)
    styles = getSampleStyleSheet()
    style_title = ParagraphStyle('TitleStyle', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=12, alignment=TA_CENTER, spaceAfter=14)
    style_bold = ParagraphStyle('BoldStyle', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=10.5, leading=14)
    style_normal = ParagraphStyle('NormalStyle', parent=styles['Normal'], fontName='Helvetica', fontSize=10.5, leading=14, spaceAfter=10)

    story = [
        Paragraph("CERTIFICACION DE INGRESOS", style_title),
        Paragraph("Señores", style_bold),
        Paragraph(f"{datos['destinatario']}", style_normal),
        Paragraph(
            f"El suscrito Contador Privado Incorporado hace constar que la empresa {datos['nombre_empresa']}, "
            f"cédula jurídica {datos['cedula_juridica']}, con actividad registrada en tributación No {datos['num_actividad']} "
            f"{datos['desc_actividad']} con dirección {datos['direccion']} obtiene ingresos brutos promedio mensual de "
            f"¢{datos['ingreso_bruto']:,.2f} Y Gastos promedios son ¢{datos['gastos']:,.2f} obteniendo Ingresos Netos "
            f"promedios por ¢{datos['ingreso_neto']:,.2f}.",
            style_normal
        ),
        Paragraph(
            f"La empresa se dedica a la Actividad de {datos['desc_actividad']} desde el {datos['fecha_inicio_actividad']}, "
            f"lo que tiene {datos['tiempo_actividad']} de actividad.<br/>"
            f"Con base en la documentación revisada de recibos de dinero y estados de cuentas, así como las declaraciones "
            f"de tributación directa, por el cual esta inscrita bajo el régimen {datos['regimen']}. correspondiente al período "
            f"del {datos['periodo_inicio']}. Al {datos['periodo_fin']}.",
            style_normal
        ),
        Paragraph(
            f"Producto del análisis de la documentación revisada y de acuerdo con el anexo que adjunto sobre los ingresos, "
            f"costos y gastos por cada mes, HACE CONSTAR que el ingreso bruto mensual de la Empresa {datos['nombre_empresa']} "
            f"es en promedio de ¢{datos['ingreso_bruto']:,.2f} ({datos['ingreso_bruto_letras']}), y su ingreso Neto es de "
            f"¢{datos['ingreso_neto']:,.2f} ({datos['ingreso_neto_letras']}) como se muestra a continuación:",
            style_normal
        ),
        Spacer(1, 6)
    ]

    t = Table([
        ["INGRESO PROMEDIO TOTAL MENSUAL", f"¢ {datos['ingreso_bruto']:,.2f}"],
        ["COSTOS Y GASTOS PROMEDIO MENSUALES", f"¢ {datos['gastos']:,.2f}"],
        ["INGRESO PROMEDIO MENSUAL, NETO", f"¢ {datos['ingreso_neto']:,.2f}"]
    ], colWidths=[280, 140])
    t.setStyle(TableStyle([
        ('FONTNAME', (0, 0), (-1, -1), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 10.5),
        ('ALIGN', (0, 0), (0, -1), 'LEFT'),
        ('ALIGN', (1, 0), (1, -1), 'RIGHT'),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
    ]))
    story.append(t)
    story.append(Spacer(1, 12))

    story.append(Paragraph(
        f"De la verificación efectuada, el suscrito Contador Privado Incorporado, HACE CONSTAR que los ingresos "
        f"arriba indicados representan lo percibido en promedio mensual por LA EMPRESA {datos['nombre_empresa']}, "
        f"para el período supracitado, el cual se muestra en anexo DE LA HOJA DE TRABAJO.<br/>"
        f"Se extiende la presente a solicitud del interesado para fines de actualización de datos en cumplimiento "
        f"a la Ley 7786.Dada en la ciudad de {datos['ciudad_emision']}. a los {datos['dia_emision']}. días del mes "
        f"de {datos['mes_emision']} ... del {datos['anio_emision']}.",
        style_normal
    ))
    story.append(Spacer(1, 24))
    story.append(Paragraph(
        f"Lic {datos['nombre_contador']}<br/>"
        f"Contador Privado Incorporado<br/>"
        f"Número de carné {datos['carne_contador']}",
        style_normal
    ))

    doc.build(story)
    buffer.seek(0)
    return buffer


# ==========================================
# 4. INTERFAZ GRÁFICA STREAMLIT
# ==========================================
st.sidebar.title("Módulos del Sistema")
opcion = st.sidebar.radio(
    "Seleccione el Menú:",
    (
        "1. Elaboración de Constancia de Salarios / Ingresos",
        "2. Certificación de Ingresos",
        "3. Histórico y Respaldos (Backup)"
    )
)

st.sidebar.markdown("---")
nombre_contador = st.sidebar.text_input("Nombre del Contador:", "Roy Franklin Esquivel Gonzalez")
carne_contador = st.sidebar.text_input("Número de Carné:", "8788")

meses_nombres_def = [
    'Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
    'Julio', 'Agosto', 'Setiembre', 'Octubre', 'Noviembre', 'Diciembre'
]

# --- MÓDULO 1: CONSTANCIA DE INGRESOS ---
if opcion == "1. Elaboración de Constancia de Salarios / Ingresos":
    st.title("1. Elaboración de Constancia de Salarios / Ingresos")
    st.info("Generación de constancias en Word, PDF y Hoja de Trabajo Excel con respaldo automático en el histórico.")

    col1, col2 = st.columns(2)
    with col1:
        destinatario = st.text_input("Destinatario:", "I.N.S")
        nombre_persona = st.text_input("Nombre Completo:", "ENYER FRANCISCO CHAVERRI MEZA")
        cedula = st.text_input("Número de Cédula:", "1-1906-0926")
        estado_civil = st.text_input("Estado Civil / Condición:", "mayor, soltero")
        detalles_actividad = st.text_input("Actividades Desempeñadas:", "limpieza de carros, mensajería y en Uber")
        direccion = st.text_input("Dirección:", "San José, Santa Ana, Brasil urbanización las promesas calle 94A")

    with col2:
        apellidos_persona = st.text_input("Apellidos de Referencia:", "Chaverri Meza")
        tiempo_actividad = st.text_input("Tiempo en la Actividad:", "1 año")
        documentos_revisados = st.text_area("Documentos Revisados:", "facturas de Gastos, entrevista con el solicitante, además en análisis en el mercado de esta actividad")
        ingreso_bruto = st.number_input("Ingreso Total Mensual (¢):", value=525000.0, step=5000.0)
        gastos = st.number_input("Costos y Gastos Mensuales (¢):", value=125000.0, step=5000.0)
        ingreso_neto = ingreso_bruto - gastos
        st.metric("Ingreso Neto Calculado", f"¢{ingreso_neto:,.2f}")
        ingreso_neto_letras = st.text_input("Ingreso Neto en Letras:", "Cuatrocientos Mil colones")

    col_a, col_b, col_c, col_d = st.columns(4)
    with col_a:
        periodo = st.text_input("Período:", "2024")
    with col_b:
        ciudad_emision = st.text_input("Ciudad de Emisión:", "San José")
    with col_c:
        dia_emision = st.text_input("Día:", "15")
    with col_d:
        mes_emision = st.text_input("Mes:", "noviembre")
        anio_emision = st.text_input("Año:", "2024")

    st.markdown("---")
    st.subheader("📊 Hoja de Trabajo Excel - Desglose Mensual")
    nota_gastos = st.text_input(
        "Nota sobre principales gastos:",
        "Los principales gastos están conformados por combustible, utiles de oficina, teléfono y administrativos"
    )

    with st.expander("👁️ Ver / Editar tabla mensual de la Hoja de Trabajo"):
        meses_custom = []
        col_m1, col_m2 = st.columns(2)
        for idx, m_nombre in enumerate(meses_nombres_def):
            col_target = col_m1 if idx < 6 else col_m2
            with col_target:
                ing_m = st.number_input(f"Ingreso {m_nombre} (¢)", value=float(ingreso_bruto), key=f"c_ing_{idx}")
                gas_m = st.number_input(f"Gasto {m_nombre} (¢)", value=float(gastos), key=f"c_gas_{idx}")
                meses_custom.append({'mes': m_nombre, 'ingreso': ing_m, 'gasto': gas_m})

    datos = {
        'destinatario': destinatario, 'nombre_persona': nombre_persona, 'cedula': cedula,
        'estado_civil': estado_civil, 'detalles_actividad': detalles_actividad, 'direccion': direccion,
        'apellidos_persona': apellidos_persona, 'tiempo_actividad': tiempo_actividad,
        'documentos_revisados': documentos_revisados, 'ingreso_bruto': ingreso_bruto,
        'gastos': gastos, 'ingreso_neto': ingreso_neto, 'ingreso_neto_letras': ingreso_neto_letras,
        'periodo': periodo, 'ciudad_emision': ciudad_emision, 'dia_emision': dia_emision,
        'mes_emision': mes_emision, 'anio_emision': anio_emision,
        'nombre_contador': nombre_contador, 'carne_contador': carne_contador,
        'nota_gastos': nota_gastos
    }

    if st.button("💾 Procesar, Guardar en Histórico y Habilitar Descargas", type="primary"):
        buf_word = generar_docx_constancia(datos)
        buf_pdf = generar_pdf_constancia(datos)
        buf_excel = generar_hoja_trabajo_excel(datos, meses_custom)

        guardar_en_historial(
            "Constancia de Ingresos", nombre_persona, cedula, destinatario,
            ingreso_bruto, gastos, ingreso_neto, datos, meses_custom,
            buf_word.getvalue(), buf_pdf.getvalue(), buf_excel.getvalue()
        )
        st.session_state['constancia_lista'] = {
            'docx': buf_word.getvalue(),
            'pdf': buf_pdf.getvalue(),
            'xlsx': buf_excel.getvalue(),
            'nombre': nombre_persona.replace(' ', '_')
        }
        st.success("✅ ¡Documentos generados y respaldados en el Histórico con éxito!")

    if 'constancia_lista' in st.session_state:
        arch = st.session_state['constancia_lista']
        c_d1, c_d2, c_d3 = st.columns(3)
        with c_d1:
            st.download_button(
                label="📄 Descargar Word (.docx)",
                data=arch['docx'],
                file_name=f"Constancia_Ingresos_{arch['nombre']}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
        with c_d2:
            st.download_button(
                label="📕 Descargar PDF (.pdf)",
                data=arch['pdf'],
                file_name=f"Constancia_Ingresos_{arch['nombre']}.pdf",
                mime="application/pdf"
            )
        with c_d3:
            st.download_button(
                label="📊 Descargar Hoja Trabajo (.xlsx)",
                data=arch['xlsx'],
                file_name=f"Hoja_de_Trabajo_{arch['nombre']}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

# --- MÓDULO 2: CERTIFICACIÓN DE INGRESOS ---
elif opcion == "2. Certificación de Ingresos":
    st.title("2. Certificación de Ingresos")
    st.info("Generación de certificaciones en Word, PDF y Hoja de Trabajo Excel con respaldo automático en el histórico.")

    col1, col2 = st.columns(2)
    with col1:
        destinatario = st.text_input("Destinatario:", "BAC")
        nombre_empresa = st.text_input("Razón Social / Empresa:", "MIRACOST SOCIEDAD DE RESPONSABILIDAD LIMITADA")
        cedula_juridica = st.text_input("Cédula Jurídica:", "3-102-803062")
        num_actividad = st.text_input("Nº Actividad Tributaria:", "523102")
        desc_actividad = st.text_input("Descripción Actividad:", "Venta al por menor de Cosméticos y Perfumes")
        direccion = st.text_input("Dirección:", "Heredia, Ulloa (Barreal) Ciudad Cariari, Los Arcos rotonda 7 casa 170")

    with col2:
        fecha_inicio_actividad = st.text_input("Fecha Inicio Actividad:", "06-11-2024")
        tiempo_actividad = st.text_input("Tiempo de Actividad:", "11 mes")
        regimen = st.text_input("Régimen Tributario:", "simplificado")
        periodo_inicio = st.text_input("Período Inicio:", "01-01-2025")
        periodo_fin = st.text_input("Período Fin:", "31-08-2025")
        ingreso_bruto = st.number_input("Ingreso Bruto Promedio Mensual (¢):", value=199985.20, step=1000.0)
        gastos = st.number_input("Gastos Promedio Mensuales (¢):", value=58372.00, step=1000.0)
        ingreso_neto = ingreso_bruto - gastos
        st.metric("Ingreso Neto Promedio Calculado", f"¢{ingreso_neto:,.2f}")

    col_a, col_b = st.columns(2)
    with col_a:
        ingreso_bruto_letras = st.text_input("Ingreso Bruto en Letras:", "Ciento Noventa y nueve mil novecientos ochenta y cinco con 20/100")
    with col_b:
        ingreso_neto_letras = st.text_input("Ingreso Neto en Letras:", "Ciento cuarenta y un mil seiscientos trece con 20-100.")

    col_c, col_d, col_e = st.columns(3)
    with col_c:
        ciudad_emision = st.text_input("Ciudad de Emisión:", "Heredia")
    with col_d:
        dia_emision = st.text_input("Día:", "06")
    with col_e:
        mes_emision = st.text_input("Mes:", "Setiembre")
        anio_emision = st.text_input("Año:", "2025")

    st.markdown("---")
    st.subheader("📊 Hoja de Trabajo Excel - Desglose Mensual")
    nota_gastos = st.text_input(
        "Nota sobre principales gastos:",
        "Los principales gastos están conformados por combustible, utiles de oficina, teléfono y administrativos"
    )

    with st.expander("👁️ Ver / Editar tabla mensual de la Hoja de Trabajo"):
        meses_custom = []
        col_m1, col_m2 = st.columns(2)
        for idx, m_nombre in enumerate(meses_nombres_def):
            col_target = col_m1 if idx < 6 else col_m2
            with col_target:
                ing_m = st.number_input(f"Ingreso {m_nombre} (¢)", value=float(ingreso_bruto), key=f"cert_ing_{idx}")
                gas_m = st.number_input(f"Gasto {m_nombre} (¢)", value=float(gastos), key=f"cert_gas_{idx}")
                meses_custom.append({'mes': m_nombre, 'ingreso': ing_m, 'gasto': gas_m})

    datos = {
        'destinatario': destinatario, 'nombre_empresa': nombre_empresa, 'cedula_juridica': cedula_juridica,
        'num_actividad': num_actividad, 'desc_actividad': desc_actividad, 'direccion': direccion,
        'fecha_inicio_actividad': fecha_inicio_actividad, 'tiempo_actividad': tiempo_actividad,
        'regimen': regimen, 'periodo_inicio': periodo_inicio, 'periodo_fin': periodo_fin,
        'ingreso_bruto': ingreso_bruto, 'gastos': gastos, 'ingreso_neto': ingreso_neto,
        'ingreso_bruto_letras': ingreso_bruto_letras, 'ingreso_neto_letras': ingreso_neto_letras,
        'ciudad_emision': ciudad_emision, 'dia_emision': dia_emision, 'mes_emision': mes_emision,
        'anio_emision': anio_emision, 'nombre_contador': nombre_contador, 'carne_contador': carne_contador,
        'nota_gastos': nota_gastos
    }

    if st.button("💾 Procesar, Guardar en Histórico y Habilitar Descargas", type="primary"):
        buf_word = generar_docx_certificacion(datos)
        buf_pdf = generar_pdf_certificacion(datos)
        buf_excel = generar_hoja_trabajo_excel(datos, meses_custom)

        guardar_en_historial(
            "Certificación de Ingresos", nombre_empresa, cedula_juridica, destinatario,
            ingreso_bruto, gastos, ingreso_neto, datos, meses_custom,
            buf_word.getvalue(), buf_pdf.getvalue(), buf_excel.getvalue()
        )
        st.session_state['certificacion_lista'] = {
            'docx': buf_word.getvalue(),
            'pdf': buf_pdf.getvalue(),
            'xlsx': buf_excel.getvalue(),
            'nombre': nombre_empresa.replace(' ', '_')
        }
        st.success("✅ ¡Certificación y Hoja de Trabajo respaldadas en el Histórico con éxito!")

    if 'certificacion_lista' in st.session_state:
        arch = st.session_state['certificacion_lista']
        c_d1, c_d2, c_d3 = st.columns(3)
        with c_d1:
            st.download_button(
                label="📄 Descargar Word (.docx)",
                data=arch['docx'],
                file_name=f"Certificacion_Ingresos_{arch['nombre']}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
        with c_d2:
            st.download_button(
                label="📕 Descargar PDF (.pdf)",
                data=arch['pdf'],
                file_name=f"Certificacion_Ingresos_{arch['nombre']}.pdf",
                mime="application/pdf"
            )
        with c_d3:
            st.download_button(
                label="📊 Descargar Hoja Trabajo (.xlsx)",
                data=arch['xlsx'],
                file_name=f"Hoja_de_Trabajo_{arch['nombre']}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

# --- MÓDULO 3: HISTÓRICO Y BACKUP ---
else:
    st.title("3. Histórico de Documentos y Respaldo (Backup)")
    st.info("Consulte todos los documentos generados, vuelva a descargarlos en Word, PDF o Excel, o exporte un respaldo completo del sistema.")

    col_bkp1, col_bkp2 = st.columns([2, 1])
    with col_bkp1:
        st.subheader("📦 Exportar Respaldo Completo (Backup)")
        st.write("Descargue una carpeta comprimida (.ZIP) que contiene la base de datos y todos los archivos históricos en Word, PDF y Excel.")
        zip_data = generar_backup_zip()
        fecha_bkp = datetime.now().strftime("%Y%m%d_%H%M")
        st.download_button(
            label="⬇️ Descargar Backup Completo (.ZIP)",
            data=zip_data,
            file_name=f"Backup_Bufete_Contable_{fecha_bkp}.zip",
            mime="application/zip",
            type="primary"
        )

    with col_bkp2:
        st.subheader("🔄 Restaurar Base de Datos")
        uploaded_db = st.file_uploader("Subir archivo historial_bufete.db", type=["db"])
        if uploaded_db is not None:
            if st.button("Restaurar Respaldo"):
                with open(DB_PATH, "wb") as f:
                    f.write(uploaded_db.getbuffer())
                st.success("✅ Base de datos restaurada. Recargue la página para ver los registros.")

    st.markdown("---")
    st.subheader("🗂️ Registro Histórico de Documentos Emitidos")

    registros = obtener_historial()
    if not registros:
        st.warning("Aún no se han registrado documentos en el histórico.")
    else:
        busqueda = st.text_input("🔍 Buscar por nombre, empresa o número de cédula:", "")
        for reg in registros:
            reg_id, fecha, tipo, cliente, cedula, dest, bruto, gastos, neto = reg
            if busqueda.lower() in cliente.lower() or busqueda.lower() in cedula.lower() or busqueda.lower() in tipo.lower():
                with st.container():
                    c1, c2, c3, c4 = st.columns([3, 2, 2, 3])
                    with c1:
                        st.markdown(f"**#{reg_id} | {cliente}**")
                        st.caption(f"Cédula: {cedula} • Destino: {dest}")
                    with c2:
                        st.write(f"📌 {tipo}")
                        st.caption(f"Fecha: {fecha}")
                    with c3:
                        st.write(f"**Neto: ¢{neto:,.2f}**")
                        st.caption(f"Bruto: ¢{bruto:,.2f}")
                    with c4:
                        archivos = obtener_archivos_registro(reg_id)
                        if archivos:
                            _, _, b_docx, b_pdf, b_xlsx = archivos
                            safe_n = cliente.replace(' ', '_')
                            pref = "Constancia" if "Constancia" in tipo else "Certificacion"
                            b1, b2, b3 = st.columns(3)
                            with b1:
                                st.download_button("📄 Word", b_docx, f"{pref}_{safe_n}.docx", key=f"h_w_{reg_id}")
                            with b2:
                                st.download_button("📕 PDF", b_pdf, f"{pref}_{safe_n}.pdf", key=f"h_p_{reg_id}")
                            with b3:
                                st.download_button("📊 Excel", b_xlsx, f"Hoja_Trabajo_{safe_n}.xlsx", key=f"h_x_{reg_id}")
                    st.divider()
