import streamlit as st
import io
import os
import json
import zipfile
import sqlite3
from datetime import datetime
from PIL import Image
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image as RLImage
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT
from reportlab.lib import colors

st.set_page_config(page_title="Bufete Contable", page_icon="⚖️", layout="wide")

DB_PATH = "historial_bufete.db"
LOGO_PATH = "logo_bufete.png"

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

def actualizar_en_historial(reg_id, tipo_doc, cliente, cedula, destinatario, bruto, gastos, neto, datos_dict, meses_list, docx_bytes, pdf_bytes, xlsx_bytes):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    fecha_actual = datetime.now().strftime("%Y-%m-%d %H:%M:%S") + " (Editado)"
    c.execute('''
        UPDATE documentos_historial
        SET fecha_registro = ?, tipo_documento = ?, cliente_nombre = ?, cedula = ?, destinatario = ?,
            ingreso_bruto = ?, gastos = ?, ingreso_neto = ?, datos_json = ?, meses_json = ?,
            archivo_docx = ?, archivo_pdf = ?, archivo_xlsx = ?
        WHERE id = ?
    ''', (
        fecha_actual, tipo_doc, cliente, cedula, destinatario,
        bruto, gastos, neto, json.dumps(datos_dict, ensure_ascii=False), json.dumps(meses_list, ensure_ascii=False),
        docx_bytes, pdf_bytes, xlsx_bytes, reg_id
    ))
    conn.commit()
    conn.close()

def eliminar_registro_historial(reg_id):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('DELETE FROM documentos_historial WHERE id = ?', (reg_id,))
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

def obtener_datos_completos_registro(reg_id):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('''
        SELECT id, tipo_documento, datos_json, meses_json
        FROM documentos_historial WHERE id = ?
    ''', (reg_id,))
    row = c.fetchone()
    conn.close()
    if row:
        return {
            'id': row[0],
            'tipo_documento': row[1],
            'datos': json.loads(row[2]) if row[2] else {},
            'meses': json.loads(row[3]) if row[3] else []
        }
    return None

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
        if os.path.exists(LOGO_PATH):
            zf.write(LOGO_PATH, arcname="logo_bufete.png")
        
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
    num_meses = max(1, len(meses_data))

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
# 3. AUXILIARES DE DISEÑO Y REDACCIÓN
# ==========================================
def obtener_tratamiento_textos(tratamiento):
    if tratamiento == "Señora":
        return "la señora", "La señora", "vecina", "inscrita"
    elif tratamiento == "Señorita":
        return "la señorita", "La señorita", "vecina", "inscrita"
    else:
        return "el señor", "El señor", "vecino", "inscrito"

def configurar_estilo_profesional_docx(doc):
    style_normal = doc.styles['Normal']
    style_normal.font.name = 'Georgia'
    style_normal.font.size = Pt(11)
    style_normal.font.color.rgb = RGBColor(30, 30, 30)

    for section in doc.sections:
        section.top_margin = Inches(1.1)
        section.bottom_margin = Inches(0.9)
        section.left_margin = Inches(0.95)
        section.right_margin = Inches(0.95)
        section.header_distance = Inches(0.45)

def agregar_borde_inferior_celda_docx(cell, color_hex="1B365D", sz="12"):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(tcBorders)

def estilizar_tabla_financiera_docx(table):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for idx, row in enumerate(table.rows):
        is_last = (idx == len(table.rows) - 1)
        for c_idx, cell in enumerate(row.cells):
            cell.width = Inches(4.3) if c_idx == 0 else Inches(2.2)
            tcPr = cell._tc.get_or_add_tcPr()
            if is_last:
                shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="EEF2F6"/>')
                tcPr.append(shd)
                borders = parse_xml(
                    f'<w:tcBorders {nsdecls("w")}>'
                    f'<w:top w:val="single" w:sz="6" w:space="0" w:color="1B365D"/>'
                    f'<w:bottom w:val="double" w:sz="8" w:space="0" w:color="1B365D"/>'
                    f'</w:tcBorders>'
                )
            else:
                borders = parse_xml(
                    f'<w:tcBorders {nsdecls("w")}>'
                    f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="D1D5DB"/>'
                    f'</w:tcBorders>'
                )
            tcPr.append(borders)
            for p in cell.paragraphs:
                p.paragraph_format.space_before = Pt(3)
                p.paragraph_format.space_after = Pt(3)
                for r in p.runs:
                    r.font.name = 'Georgia'
                    r.font.size = Pt(10.5)
                    if is_last:
                        r.font.color.rgb = RGBColor(27, 54, 93)

def agregar_encabezado_corporativo_docx(doc, datos):
    section = doc.sections[0]
    header = section.header
    p_init = header.paragraphs[0]
    p_init.paragraph_format.space_after = Pt(0)

    htable = header.add_table(rows=1, cols=2, width=Inches(6.6))
    htable.alignment = WD_TABLE_ALIGNMENT.CENTER

    cell_left = htable.cell(0, 0)
    cell_right = htable.cell(0, 1)
    cell_left.width = Inches(4.7)
    cell_right.width = Inches(1.9)

    agregar_borde_inferior_celda_docx(cell_left, color_hex="1B365D", sz="12")
    agregar_borde_inferior_celda_docx(cell_right, color_hex="1B365D", sz="12")

    p_left = cell_left.paragraphs[0]
    p_left.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_left.paragraph_format.space_after = Pt(4)
    p_left.paragraph_format.line_spacing = 1.1

    r_nombre = p_left.add_run(f"Lic {datos['nombre_contador']}\n")
    r_nombre.bold = True
    r_nombre.font.name = 'Georgia'
    r_nombre.font.size = Pt(11.5)
    r_nombre.font.color.rgb = RGBColor(27, 54, 93)

    r_sub = p_left.add_run(
        f"Contador Privado Carne {datos['carne_contador']}\n"
        f"{datos['telefono_bufete']} {datos['ubicacion_bufete']}, {datos['correo_bufete']}"
    )
    r_sub.font.name = 'Georgia'
    r_sub.font.size = Pt(9.5)
    r_sub.font.color.rgb = RGBColor(75, 85, 99)

    p_right = cell_right.paragraphs[0]
    p_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_right.paragraph_format.space_after = Pt(4)

    if os.path.exists(LOGO_PATH):
        try:
            run_img = p_right.add_run()
            run_img.add_picture(LOGO_PATH, width=Inches(1.35))
        except Exception:
            pass

def construir_tabla_encabezado_pdf(datos, styles):
    style_hdr_name = ParagraphStyle(
        'HdrName', parent=styles['Normal'], fontName='Times-Bold', fontSize=11.5,
        leading=14, textColor=colors.HexColor("#1B365D")
    )
    style_hdr_info = ParagraphStyle(
        'HdrInfo', parent=styles['Normal'], fontName='Times-Roman', fontSize=9.5,
        leading=12.5, textColor=colors.HexColor("#4B5563")
    )

    left_content = [
        Paragraph(f"Lic {datos['nombre_contador']}", style_hdr_name),
        Paragraph(
            f"Contador Privado Carne {datos['carne_contador']}<br/>"
            f"{datos['telefono_bufete']} {datos['ubicacion_bufete']}, {datos['correo_bufete']}",
            style_hdr_info
        )
    ]

    right_content = ""
    if os.path.exists(LOGO_PATH):
        try:
            with Image.open(LOGO_PATH) as im:
                w_orig, h_orig = im.size
                aspect = h_orig / float(w_orig)
                target_w = 95
                target_h = min(55, target_w * aspect)
            right_content = RLImage(LOGO_PATH, width=target_w, height=target_h)
        except Exception:
            right_content = ""

    hdr_table = Table([[left_content, right_content]], colWidths=[345, 135])
    hdr_table.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('ALIGN', (0, 0), (0, 0), 'LEFT'),
        ('ALIGN', (1, 0), (1, 0), 'RIGHT'),
        ('LINEBELOW', (0, 0), (-1, -1), 1.5, colors.HexColor("#1B365D")),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
        ('LEFTPADDING', (0, 0), (-1, -1), 0),
        ('RIGHTPADDING', (0, 0), (-1, -1), 0),
    ]))
    return hdr_table


# ==========================================
# 4. GENERADORES WORD (.DOCX) Y PDF (.PDF)
# ==========================================
def generar_docx_constancia(datos):
    doc = Document()
    configurar_estilo_profesional_docx(doc)
    agregar_encabezado_corporativo_docx(doc, datos)

    art_min, art_may, vecino_txt, inscrito_txt = obtener_tratamiento_textos(datos['tratamiento'])

    if datos['inscrito_tributacion'] == "Sí, inscrito(a) ante Tributación Directa":
        texto_tributacion = (
            f"{art_may} {datos['apellidos_persona']} se dedica a la actividad de {datos['detalles_actividad']}, "
            f"debidamente {inscrito_txt} ante Tributación Directa bajo el régimen {datos['regimen_tributario']}, "
            f"desde hace {datos['tiempo_actividad']}."
        )
    else:
        texto_tributacion = (
            f"{art_may} {datos['apellidos_persona']} se dedica a la actividad informal sin registros en Tributación Directa "
            f"de {datos['detalles_actividad']} desde hace {datos['tiempo_actividad']}."
        )

    p_titulo = doc.add_paragraph()
    p_titulo.paragraph_format.space_before = Pt(6)
    p_titulo.paragraph_format.space_after = Pt(12)
    run_titulo = p_titulo.add_run("CONSTANCIA DE INGRESOS")
    run_titulo.bold = True
    run_titulo.font.name = 'Georgia'
    run_titulo.font.size = Pt(13)
    run_titulo.font.color.rgb = RGBColor(27, 54, 93)
    p_titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

    p_dest = doc.add_paragraph()
    p_dest.paragraph_format.space_after = Pt(10)
    r_sen = p_dest.add_run("Señores\n")
    r_sen.bold = True
    p_dest.add_run(f"{datos['destinatario']}")

    p_cuerpo1 = doc.add_paragraph()
    p_cuerpo1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_cuerpo1.paragraph_format.line_spacing = 1.15
    p_cuerpo1.paragraph_format.space_after = Pt(8)
    p_cuerpo1.add_run(
        f"El suscrito Contador Privado Incorporado hace constar que {art_min} {datos['nombre_persona']}, "
        f"cédula {datos['cedula']}, {datos['estado_civil']}, quien labora en su actividad como "
        f"{datos['detalles_actividad']}, {vecino_txt} de {datos['direccion']}, obtiene ingresos netos por los montos que "
        f"indico más adelante. {texto_tributacion}"
    )

    p_cuerpo2 = doc.add_paragraph()
    p_cuerpo2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_cuerpo2.paragraph_format.line_spacing = 1.15
    p_cuerpo2.paragraph_format.space_after = Pt(8)
    p_cuerpo2.add_run(
        f"Con base en la documentación revisada, entre ellas: {datos['documentos_revisados']}.\n"
        f"Producto del análisis de la documentación revisada y de acuerdo con el comportamiento de este tipo "
        f"de actividad, HACE CONSTAR que el estudio se realizó del {datos['fecha_estudio_inicio']} al {datos['fecha_estudio_fin']} "
        f"({datos['cantidad_meses']} meses), obteniendo los siguientes resultados anuales:"
    )

    table_anual = doc.add_table(rows=3, cols=2)
    filas_anuales = [
        ("Ingresos Brutos anuales", f"¢ {datos['ingreso_bruto_anual']:,.2f}"),
        ("Gastos Brutos anuales", f"¢ {datos['gastos_brutos_anual']:,.2f}"),
        ("Ingresos Netos anuales", f"¢ {datos['ingreso_neto_anual']:,.2f}")
    ]
    for i, (concepto, monto) in enumerate(filas_anuales):
        row = table_anual.rows[i]
        row.cells[0].paragraphs[0].add_run(concepto).bold = True
        p2 = row.cells[1].paragraphs[0]
        p2.add_run(monto).bold = True
        p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    estilizar_tabla_financiera_docx(table_anual)

    p_intermedio = doc.add_paragraph()
    p_intermedio.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_intermedio.paragraph_format.space_before = Pt(10)
    p_intermedio.paragraph_format.space_after = Pt(6)
    p_intermedio.paragraph_format.line_spacing = 1.15
    p_intermedio.add_run(
        f"Asimismo, se detallan los montos promedios mensuales correspondientes al período analizado "
        f"(ingreso neto promedio mensual de ¢{datos['ingreso_neto_mensual']:,.2f}, {datos['ingreso_neto_letras']}):"
    )

    table_mensual = doc.add_table(rows=3, cols=2)
    filas_mensuales = [
        ("Ingresos Brutos promedios mensuales", f"¢ {datos['ingreso_bruto_mensual']:,.2f}"),
        ("Gastos promedios mensuales", f"¢ {datos['gastos_mensuales']:,.2f}"),
        ("Ingresos Netos promedios mensuales", f"¢ {datos['ingreso_neto_mensual']:,.2f}")
    ]
    for i, (concepto, monto) in enumerate(filas_mensuales):
        row = table_mensual.rows[i]
        row.cells[0].paragraphs[0].add_run(concepto).bold = True
        p2 = row.cells[1].paragraphs[0]
        p2.add_run(monto).bold = True
        p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    estilizar_tabla_financiera_docx(table_mensual)

    p_final = doc.add_paragraph()
    p_final.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_final.paragraph_format.space_before = Pt(10)
    p_final.paragraph_format.line_spacing = 1.15
    p_final.add_run(
        f"De la verificación efectuada, el suscrito Contador Privado Incorporado, HACE CONSTAR que los ingresos "
        f"arriba indicados representan lo percibido por {art_min} {datos['apellidos_persona']}, "
        f"para el período comprendido del {datos['fecha_estudio_inicio']} al {datos['fecha_estudio_fin']}, cuyo detalle se adjunta en la Hoja de Trabajo.\n"
        f"Se extiende la presente a solicitud del interesado. Dada en la ciudad de {datos['ciudad_emision']} a los "
        f"{datos['dia_emision']} días del mes de {datos['mes_emision']} del {datos['anio_emision']}."
    )

    p_firma = doc.add_paragraph()
    p_firma.paragraph_format.space_before = Pt(22)
    p_firma.paragraph_format.line_spacing = 1.15
    r_f1 = p_firma.add_run(f"Lic {datos['nombre_contador']}\n")
    r_f1.bold = True
    r_f1.font.color.rgb = RGBColor(27, 54, 93)
    p_firma.add_run(
        f"Contador Privado Incorporado\nNúmero de carné {datos['carne_contador']}\n"
        f"Se adhiere timbre según Ley Nº 6614 al original"
    )

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

def generar_pdf_constancia(datos):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=letter, rightMargin=65, leftMargin=65, topMargin=45, bottomMargin=50)
    styles = getSampleStyleSheet()
    style_title = ParagraphStyle('TitleStyle', parent=styles['Normal'], fontName='Times-Bold', fontSize=13, alignment=TA_CENTER, textColor=colors.HexColor("#1B365D"), spaceBefore=8, spaceAfter=12)
    style_bold = ParagraphStyle('BoldStyle', parent=styles['Normal'], fontName='Times-Bold', fontSize=10.5, leading=14)
    style_normal = ParagraphStyle('NormalStyle', parent=styles['Normal'], fontName='Times-Roman', fontSize=10.5, leading=14, alignment=TA_JUSTIFY, spaceAfter=8)
    style_left = ParagraphStyle('LeftStyle', parent=styles['Normal'], fontName='Times-Roman', fontSize=10.5, leading=14, alignment=TA_LEFT, spaceAfter=6)

    art_min, art_may, vecino_txt, inscrito_txt = obtener_tratamiento_textos(datos['tratamiento'])

    if datos['inscrito_tributacion'] == "Sí, inscrito(a) ante Tributación Directa":
        texto_tributacion = f"{art_may} {datos['apellidos_persona']} se dedica a la actividad de {datos['detalles_actividad']}, debidamente {inscrito_txt} ante Tributación Directa bajo el régimen {datos['regimen_tributario']}, desde hace {datos['tiempo_actividad']}."
    else:
        texto_tributacion = f"{art_may} {datos['apellidos_persona']} se dedica a la actividad informal sin registros en Tributación Directa de {datos['detalles_actividad']} desde hace {datos['tiempo_actividad']}."

    estilo_tabla_pdf = TableStyle([
        ('FONTNAME', (0, 0), (-1, -1), 'Times-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 10),
        ('ALIGN', (0, 0), (0, -1), 'LEFT'),
        ('ALIGN', (1, 0), (1, -1), 'RIGHT'),
        ('LINEBELOW', (0, 0), (-1, 1), 0.5, colors.HexColor("#D1D5DB")),
        ('LINEABOVE', (0, 2), (-1, 2), 0.8, colors.HexColor("#1B365D")),
        ('LINEBELOW', (0, 2), (-1, 2), 1.2, colors.HexColor("#1B365D")),
        ('BACKGROUND', (0, 2), (-1, 2), colors.HexColor("#EEF2F6")),
        ('TEXTCOLOR', (0, 2), (-1, 2), colors.HexColor("#1B365D")),
        ('TOPPADDING', (0, 0), (-1, -1), 4),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
    ])

    story = [
        construir_tabla_encabezado_pdf(datos, styles),
        Paragraph("CONSTANCIA DE INGRESOS", style_title),
        Paragraph("Señores", style_bold),
        Paragraph(f"{datos['destinatario']}", style_left),
        Paragraph(
            f"El suscrito Contador Privado Incorporado hace constar que {art_min} {datos['nombre_persona']}, "
            f"cédula {datos['cedula']}, {datos['estado_civil']}, quien labora en su actividad como "
            f"{datos['detalles_actividad']}, {vecino_txt} de {datos['direccion']}, obtiene ingresos netos por los montos que "
            f"indico más adelante. {texto_tributacion}",
            style_normal
        ),
        Paragraph(
            f"Con base en la documentación revisada, entre ellas: {datos['documentos_revisados']}.<br/>"
            f"Producto del análisis de la documentación revisada y de acuerdo con el comportamiento de este tipo "
            f"de actividad, HACE CONSTAR que el estudio se realizó del {datos['fecha_estudio_inicio']} al {datos['fecha_estudio_fin']} "
            f"({datos['cantidad_meses']} meses), obteniendo los siguientes resultados anuales:",
            style_normal
        ),
        Spacer(1, 4)
    ]

    t1 = Table([
        ["Ingresos Brutos anuales", f"¢ {datos['ingreso_bruto_anual']:,.2f}"],
        ["Gastos Brutos anuales", f"¢ {datos['gastos_brutos_anual']:,.2f}"],
        ["Ingresos Netos anuales", f"¢ {datos['ingreso_neto_anual']:,.2f}"]
    ], colWidths=[310, 150])
    t1.setStyle(estilo_tabla_pdf)
    story.append(t1)
    story.append(Spacer(1, 8))

    story.append(Paragraph(
        f"Asimismo, se detallan los montos promedios mensuales correspondientes al período analizado "
        f"(ingreso neto promedio mensual de ¢{datos['ingreso_neto_mensual']:,.2f}, {datos['ingreso_neto_letras']}):",
        style_normal
    ))

    t2 = Table([
        ["Ingresos Brutos promedios mensuales", f"¢ {datos['ingreso_bruto_mensual']:,.2f}"],
        ["Gastos promedios mensuales", f"¢ {datos['gastos_mensuales']:,.2f}"],
        ["Ingresos Netos promedios mensuales", f"¢ {datos['ingreso_neto_mensual']:,.2f}"]
    ], colWidths=[310, 150])
    t2.setStyle(estilo_tabla_pdf)
    story.append(t2)
    story.append(Spacer(1, 10))

    story.append(Paragraph(
        f"De la verificación efectuada, el suscrito Contador Privado Incorporado, HACE CONSTAR que los ingresos "
        f"arriba indicados representan lo percibido por {art_min} {datos['apellidos_persona']}, "
        f"para el período comprendido del {datos['fecha_estudio_inicio']} al {datos['fecha_estudio_fin']}, cuyo detalle se adjunta en la Hoja de Trabajo.<br/>"
        f"Se extiende la presente a solicitud del interesado. Dada en la ciudad de {datos['ciudad_emision']} a los "
        f"{datos['dia_emision']} días del mes de {datos['mes_emision']} del {datos['anio_emision']}.",
        style_normal
    ))
    story.append(Spacer(1, 20))
    story.append(Paragraph(
        f"<b><font color='#1B365D'>Lic {datos['nombre_contador']}</font></b><br/>"
        f"Contador Privado Incorporado<br/>"
        f"Número de carné {datos['carne_contador']}<br/>"
        f"Se adhiere timbre según Ley Nº 6614 al original",
        style_left
    ))

    doc.build(story)
    buffer.seek(0)
    return buffer

def generar_docx_certificacion(datos):
    doc = Document()
    configurar_estilo_profesional_docx(doc)
    agregar_encabezado_corporativo_docx(doc, datos)

    p_titulo = doc.add_paragraph()
    p_titulo.paragraph_format.space_before = Pt(6)
    p_titulo.paragraph_format.space_after = Pt(12)
    run_titulo = p_titulo.add_run("CERTIFICACION DE INGRESOS")
    run_titulo.bold = True
    run_titulo.font.name = 'Georgia'
    run_titulo.font.size = Pt(13)
    run_titulo.font.color.rgb = RGBColor(27, 54, 93)
    p_titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

    p_dest = doc.add_paragraph()
    p_dest.paragraph_format.space_after = Pt(10)
    r_sen = p_dest.add_run("Señores\n")
    r_sen.bold = True
    p_dest.add_run(f"{datos['destinatario']}")

    p_cuerpo1 = doc.add_paragraph()
    p_cuerpo1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_cuerpo1.paragraph_format.line_spacing = 1.15
    p_cuerpo1.paragraph_format.space_after = Pt(8)
    p_cuerpo1.add_run(
        f"El suscrito Contador Privado Incorporado hace constar que la empresa {datos['nombre_empresa']}, "
        f"cédula jurídica {datos['cedula_juridica']}, con actividad registrada en tributación No {datos['num_actividad']} "
        f"{datos['desc_actividad']} con dirección {datos['direccion']}, se dedica a dicha actividad desde el {datos['fecha_inicio_actividad']}, "
        f"contando con {datos['tiempo_actividad']} de actividad."
    )

    p_cuerpo2 = doc.add_paragraph()
    p_cuerpo2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_cuerpo2.paragraph_format.line_spacing = 1.15
    p_cuerpo2.paragraph_format.space_after = Pt(8)
    p_cuerpo2.add_run(
        f"Con base en la documentación revisada de recibos de dinero, estados de cuenta y declaraciones "
        f"de Tributación Directa bajo el régimen {datos['regimen']}, HACE CONSTAR que el estudio se realizó del "
        f"{datos['fecha_estudio_inicio']} al {datos['fecha_estudio_fin']} ({datos['cantidad_meses']} meses), "
        f"obteniendo los siguientes resultados anuales:"
    )

    table_anual = doc.add_table(rows=3, cols=2)
    filas_anuales = [
        ("Ingresos Brutos anuales", f"¢ {datos['ingreso_bruto_anual']:,.2f}"),
        ("Gastos Brutos anuales", f"¢ {datos['gastos_brutos_anual']:,.2f}"),
        ("Ingresos Netos anuales", f"¢ {datos['ingreso_neto_anual']:,.2f}")
    ]
    for i, (concepto, monto) in enumerate(filas_anuales):
        row = table_anual.rows[i]
        row.cells[0].paragraphs[0].add_run(concepto).bold = True
        p2 = row.cells[1].paragraphs[0]
        p2.add_run(monto).bold = True
        p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    estilizar_tabla_financiera_docx(table_anual)

    p_cuerpo3 = doc.add_paragraph()
    p_cuerpo3.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_cuerpo3.paragraph_format.space_before = Pt(10)
    p_cuerpo3.paragraph_format.space_after = Pt(6)
    p_cuerpo3.paragraph_format.line_spacing = 1.15
    p_cuerpo3.add_run(
        f"Asimismo, de acuerdo con el anexo de la Hoja de Trabajo, se presentan los montos promedios mensuales "
        f"(ingreso bruto promedio mensual de ¢{datos['ingreso_bruto_mensual']:,.2f}, {datos['ingreso_bruto_letras']}; "
        f"e ingreso neto promedio mensual de ¢{datos['ingreso_neto_mensual']:,.2f}, {datos['ingreso_neto_letras']}):"
    )

    table_mensual = doc.add_table(rows=3, cols=2)
    filas_mensuales = [
        ("Ingresos Brutos promedios mensuales", f"¢ {datos['ingreso_bruto_mensual']:,.2f}"),
        ("Gastos promedios mensuales", f"¢ {datos['gastos_mensuales']:,.2f}"),
        ("Ingresos Netos promedios mensuales", f"¢ {datos['ingreso_neto_mensual']:,.2f}")
    ]
    for i, (concepto, monto) in enumerate(filas_mensuales):
        row = table_mensual.rows[i]
        row.cells[0].paragraphs[0].add_run(concepto).bold = True
        p2 = row.cells[1].paragraphs[0]
        p2.add_run(monto).bold = True
        p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    estilizar_tabla_financiera_docx(table_mensual)

    p_final = doc.add_paragraph()
    p_final.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_final.paragraph_format.space_before = Pt(10)
    p_final.paragraph_format.line_spacing = 1.15
    p_final.add_run(
        f"De la verificación efectuada, el suscrito Contador Privado Incorporado, HACE CONSTAR que los ingresos "
        f"arriba indicados representan lo percibido por LA EMPRESA {datos['nombre_empresa']}, "
        f"para el período comprendido del {datos['fecha_estudio_inicio']} al {datos['fecha_estudio_fin']}, el cual se muestra en anexo DE LA HOJA DE TRABAJO.\n"
        f"Se extiende la presente a solicitud del interesado para fines de actualización de datos en cumplimiento "
        f"a la Ley 7786. Dada en la ciudad de {datos['ciudad_emision']} a los {datos['dia_emision']} días del mes "
        f"de {datos['mes_emision']} del {datos['anio_emision']}."
    )

    p_firma = doc.add_paragraph()
    p_firma.paragraph_format.space_before = Pt(22)
    p_firma.paragraph_format.line_spacing = 1.15
    r_f1 = p_firma.add_run(f"Lic {datos['nombre_contador']}\n")
    r_f1.bold = True
    r_f1.font.color.rgb = RGBColor(27, 54, 93)
    p_firma.add_run(f"Contador Privado Incorporado\nNúmero de carné {datos['carne_contador']}")

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

def generar_pdf_certificacion(datos):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=letter, rightMargin=65, leftMargin=65, topMargin=45, bottomMargin=50)
    styles = getSampleStyleSheet()
    style_title = ParagraphStyle('TitleStyle', parent=styles['Normal'], fontName='Times-Bold', fontSize=13, alignment=TA_CENTER, textColor=colors.HexColor("#1B365D"), spaceBefore=8, spaceAfter=12)
    style_bold = ParagraphStyle('BoldStyle', parent=styles['Normal'], fontName='Times-Bold', fontSize=10.5, leading=14)
    style_normal = ParagraphStyle('NormalStyle', parent=styles['Normal'], fontName='Times-Roman', fontSize=10.5, leading=14, alignment=TA_JUSTIFY, spaceAfter=8)
    style_left = ParagraphStyle('LeftStyle', parent=styles['Normal'], fontName='Times-Roman', fontSize=10.5, leading=14, alignment=TA_LEFT, spaceAfter=6)

    estilo_tabla_pdf = TableStyle([
        ('FONTNAME', (0, 0), (-1, -1), 'Times-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 10),
        ('ALIGN', (0, 0), (0, -1), 'LEFT'),
        ('ALIGN', (1, 0), (1, -1), 'RIGHT'),
        ('LINEBELOW', (0, 0), (-1, 1), 0.5, colors.HexColor("#D1D5DB")),
        ('LINEABOVE', (0, 2), (-1, 2), 0.8, colors.HexColor("#1B365D")),
        ('LINEBELOW', (0, 2), (-1, 2), 1.2, colors.HexColor("#1B365D")),
        ('BACKGROUND', (0, 2), (-1, 2), colors.HexColor("#EEF2F6")),
        ('TEXTCOLOR', (0, 2), (-1, 2), colors.HexColor("#1B365D")),
        ('TOPPADDING', (0, 0), (-1, -1), 4),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
    ])

    story = [
        construir_tabla_encabezado_pdf(datos, styles),
        Paragraph("CERTIFICACION DE INGRESOS", style_title),
        Paragraph("Señores", style_bold),
        Paragraph(f"{datos['destinatario']}", style_left),
        Paragraph(
            f"El suscrito Contador Privado Incorporado hace constar que la empresa {datos['nombre_empresa']}, "
            f"cédula jurídica {datos['cedula_juridica']}, con actividad registrada en tributación No {datos['num_actividad']} "
            f"{datos['desc_actividad']} con dirección {datos['direccion']}, se dedica a dicha actividad desde el {datos['fecha_inicio_actividad']}, "
            f"contando con {datos['tiempo_actividad']} de actividad.",
            style_normal
        ),
        Paragraph(
            f"Con base en la documentación revisada de recibos de dinero, estados de cuenta y declaraciones "
            f"de Tributación Directa bajo el régimen {datos['regimen']}, HACE CONSTAR que el estudio se realizó del "
            f"{datos['fecha_estudio_inicio']} al {datos['fecha_estudio_fin']} ({datos['cantidad_meses']} meses), "
            f"obteniendo los siguientes resultados anuales:",
            style_normal
        ),
        Spacer(1, 4)
    ]

    t1 = Table([
        ["Ingresos Brutos anuales", f"¢ {datos['ingreso_bruto_anual']:,.2f}"],
        ["Gastos Brutos anuales", f"¢ {datos['gastos_brutos_anual']:,.2f}"],
        ["Ingresos Netos anuales", f"¢ {datos['ingreso_neto_anual']:,.2f}"]
    ], colWidths=[310, 150])
    t1.setStyle(estilo_tabla_pdf)
    story.append(t1)
    story.append(Spacer(1, 8))

    story.append(Paragraph(
        f"Asimismo, de acuerdo con el anexo de la Hoja de Trabajo, se presentan los montos promedios mensuales "
        f"(ingreso bruto promedio mensual de ¢{datos['ingreso_bruto_mensual']:,.2f}, {datos['ingreso_bruto_letras']}; "
        f"e ingreso neto promedio mensual de ¢{datos['ingreso_neto_mensual']:,.2f}, {datos['ingreso_neto_letras']}):",
        style_normal
    ))

    t2 = Table([
        ["Ingresos Brutos promedios mensuales", f"¢ {datos['ingreso_bruto_mensual']:,.2f}"],
        ["Gastos promedios mensuales", f"¢ {datos['gastos_mensuales']:,.2f}"],
        ["Ingresos Netos promedios mensuales", f"¢ {datos['ingreso_neto_mensual']:,.2f}"]
    ], colWidths=[310, 150])
    t2.setStyle(estilo_tabla_pdf)
    story.append(t2)
    story.append(Spacer(1, 10))

    story.append(Paragraph(
        f"De la verificación efectuada, el suscrito Contador Privado Incorporado, HACE CONSTAR que los ingresos "
        f"arriba indicados representan lo percibido por LA EMPRESA {datos['nombre_empresa']}, "
        f"para el período comprendido del {datos['fecha_estudio_inicio']} al {datos['fecha_estudio_fin']}, el cual se muestra en anexo DE LA HOJA DE TRABAJO.<br/>"
        f"Se extiende la presente a solicitud del interesado para fines de actualización de datos en cumplimiento "
        f"a la Ley 7786. Dada en la ciudad de {datos['ciudad_emision']} a los {datos['dia_emision']} días del mes "
        f"de {datos['mes_emision']} del {datos['anio_emision']}.",
        style_normal
    ))
    story.append(Spacer(1, 20))
    story.append(Paragraph(
        f"<b><font color='#1B365D'>Lic {datos['nombre_contador']}</font></b><br/>"
        f"Contador Privado Incorporado<br/>"
        f"Número de carné {datos['carne_contador']}",
        style_left
    ))

    doc.build(story)
    buffer.seek(0)
    return buffer


# ==========================================
# 5. INTERFAZ GRÁFICA STREAMLIT
# ==========================================
st.sidebar.title("Módulos del Sistema")
opciones_menu = [
    "1. Elaboración de Constancia de Salarios / Ingresos",
    "2. Certificación de Ingresos",
    "3. Histórico y Respaldos (Backup)"
]

# Detectar si hay una edición activa en memoria para sugerir o mantener la pestaña
if 'editando_registro' in st.session_state and st.session_state['editando_registro'] is not None:
    reg_edit = st.session_state['editando_registro']
    st.sidebar.warning(f"✏️ Editando registro #{reg_edit['id']}")
    if st.sidebar.button("❌ Cancelar Edición"):
        st.session_state['editando_registro'] = None
        st.rerun()

opcion = st.sidebar.radio("Seleccione el Menú:", opciones_menu)

st.sidebar.markdown("---")
st.sidebar.subheader("Datos del Encabezado y Firma")
nombre_contador = st.sidebar.text_input("Nombre del Contador:", "Roy Franklin Esquivel Gonzalez")
carne_contador = st.sidebar.text_input("Número de Carné:", "8788")
telefono_bufete = st.sidebar.text_input("Teléfono:", "6245-4982")
ubicacion_bufete = st.sidebar.text_input("Ubicación:", "San Pedro de Poás, Alajuela")
correo_bufete = st.sidebar.text_input("Correo Electrónico:", "servicioscontables.reg@gmail.com")

st.sidebar.markdown("---")
st.sidebar.subheader("🖼️ Logo del Bufete")
logo_subido = st.sidebar.file_uploader("Subir logo (PNG / JPG):", type=["png", "jpg", "jpeg"])
if logo_subido is not None:
    with open(LOGO_PATH, "wb") as f:
        f.write(logo_subido.getbuffer())
    st.sidebar.success("Logo guardado correctamente.")

if os.path.exists(LOGO_PATH):
    st.sidebar.image(LOGO_PATH, caption="Logo activo en encabezado", width=150)

meses_nombres_def = [
    'Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
    'Julio', 'Agosto', 'Setiembre', 'Octubre', 'Noviembre', 'Diciembre'
]

# --- MÓDULO 1: CONSTANCIA DE INGRESOS ---
if opcion == "1. Elaboración de Constancia de Salarios / Ingresos":
    st.title("1. Elaboración de Constancia de Salarios / Ingresos")

    # Cargar valores si estamos editando una constancia del histórico
    edit_data = {}
    edit_meses = []
    edit_id = None
    if 'editando_registro' in st.session_state and st.session_state['editando_registro'] is not None:
        if "Constancia" in st.session_state['editando_registro']['tipo_documento']:
            edit_id = st.session_state['editando_registro']['id']
            edit_data = st.session_state['editando_registro']['datos']
            edit_meses = st.session_state['editando_registro']['meses']
            st.warning(f"✏️ **MODO EDICIÓN ACTIVO (Registro #{edit_id})**: Modifique los datos necesarios y presione el botón de guardar al final.")

    st.subheader("A. Datos Personales y Situación Tributaria")
    col1, col2 = st.columns(2)
    with col1:
        destinatario = st.text_input("Destinatario:", edit_data.get('destinatario', "I.N.S"))
        opciones_trat = ["Señor", "Señora", "Señorita"]
        idx_trat = opciones_trat.index(edit_data['tratamiento']) if edit_data.get('tratamiento') in opciones_trat else 0
        tratamiento = st.selectbox("Tratamiento:", opciones_trat, index=idx_trat)
        nombre_persona = st.text_input("Nombre Completo:", edit_data.get('nombre_persona', "ENYER FRANCISCO CHAVERRI MEZA"))
        apellidos_persona = st.text_input("Apellidos de Referencia:", edit_data.get('apellidos_persona', "Chaverri Meza"))
        cedula = st.text_input("Número de Cédula:", edit_data.get('cedula', "1-1906-0926"))
        estado_civil = st.text_input("Estado Civil / Condición:", edit_data.get('estado_civil', "mayor, soltero"))

    with col2:
        opciones_trib = [
            "No, actividad informal sin registros en Tributación Directa",
            "Sí, inscrito(a) ante Tributación Directa"
        ]
        idx_trib = opciones_trib.index(edit_data['inscrito_tributacion']) if edit_data.get('inscrito_tributacion') in opciones_trib else 0
        inscrito_tributacion = st.selectbox("¿Está inscrito(a) ante Tributación Directa?", opciones_trib, index=idx_trib)
        regimen_tributario = ""
        if inscrito_tributacion == "Sí, inscrito(a) ante Tributación Directa":
            regimen_tributario = st.text_input("Régimen Tributario en que está inscrito(a):", edit_data.get('regimen_tributario', "Régimen Simplificado / Tradicional"))
        detalles_actividad = st.text_input("Actividades Desempeñadas:", edit_data.get('detalles_actividad', "limpieza de carros, mensajería y en Uber"))
        tiempo_actividad = st.text_input("Tiempo en la Actividad:", edit_data.get('tiempo_actividad', "1 año"))
        direccion = st.text_input("Dirección:", edit_data.get('direccion', "San José, Santa Ana, Brasil urbanización las promesas calle 94A"))
        documentos_revisados = st.text_area("Documentos Revisados:", edit_data.get('documentos_revisados', "facturas de Gastos, entrevista con el solicitante, además en análisis en el mercado de esta actividad"))

    st.markdown("---")
    st.subheader("B. Desglose Mensual para Hoja de Trabajo (Hasta 12 Meses)")
    default_cant_m = int(edit_data.get('cantidad_meses', len(edit_meses) if edit_meses else 12))
    cantidad_meses = st.number_input("Cantidad de meses que comprende el estudio:", min_value=1, max_value=12, value=default_cant_m, step=1)
    nota_gastos = st.text_input(
        "Nota sobre principales gastos (Hoja de Trabajo):",
        edit_data.get('nota_gastos', "Los principales gastos están conformados por combustible, utiles de oficina, teléfono y administrativos")
    )

    meses_custom = []
    suma_ingresos_hoja = 0.0
    suma_gastos_hoja = 0.0

    col_m1, col_m2 = st.columns(2)
    for idx in range(int(cantidad_meses)):
        if idx < len(edit_meses):
            m_default = edit_meses[idx].get('mes', meses_nombres_def[idx])
            ing_default = float(edit_meses[idx].get('ingreso', 525000.0))
            gas_default = float(edit_meses[idx].get('gasto', 125000.0))
        else:
            m_default = meses_nombres_def[idx]
            ing_default = 525000.0
            gas_default = 125000.0

        col_target = col_m1 if idx < 6 else col_m2
        with col_target:
            with st.container(border=True):
                c_mes_nom, c_mes_ing, c_mes_gas = st.columns([1.2, 1.4, 1.4])
                with c_mes_nom:
                    nom_m = st.text_input(f"Mes {idx+1}", value=m_default, key=f"c_nom_{edit_id}_{idx}")
                with c_mes_ing:
                    ing_m = st.number_input("Ingresos (¢)", value=ing_default, step=5000.0, key=f"c_ing_{edit_id}_{idx}")
                with c_mes_gas:
                    gas_m = st.number_input("Gastos (¢)", value=gas_default, step=5000.0, key=f"c_gas_{edit_id}_{idx}")
                meses_custom.append({'mes': nom_m, 'ingreso': ing_m, 'gasto': gas_m})
                suma_ingresos_hoja += ing_m
                suma_gastos_hoja += gas_m

    st.caption(f"💡 Suma acumulada en la tabla mensual: **Ingresos ¢{suma_ingresos_hoja:,.2f}** | **Gastos ¢{suma_gastos_hoja:,.2f}** | **Neto ¢{(suma_ingresos_hoja - suma_gastos_hoja):,.2f}**")

    st.markdown("---")
    st.subheader("C. Período del Estudio y Montos para el Reporte")
    col_f1, col_f2 = st.columns(2)
    with col_f1:
        fecha_estudio_inicio = st.text_input("Fecha inicio del estudio:", edit_data.get('fecha_estudio_inicio', "01 de enero de 2025"))
    with col_f2:
        fecha_estudio_fin = st.text_input("Fecha fin del estudio:", edit_data.get('fecha_estudio_fin', "31 de diciembre de 2025"))

    col_an1, col_an2, col_an3 = st.columns(3)
    with col_an1:
        val_iba = float(edit_data['ingreso_bruto_anual']) if 'ingreso_bruto_anual' in edit_data and edit_id else float(suma_ingresos_hoja)
        ingreso_bruto_anual = st.number_input("Ingresos Brutos anuales (¢):", value=val_iba, step=10000.0)
    with col_an2:
        val_gba = float(edit_data['gastos_brutos_anual']) if 'gastos_brutos_anual' in edit_data and edit_id else float(suma_gastos_hoja)
        gastos_brutos_anual = st.number_input("Gastos Brutos anuales (¢):", value=val_gba, step=10000.0)
    with col_an3:
        ingreso_neto_anual = ingreso_bruto_anual - gastos_brutos_anual
        st.metric("Ingresos Netos anuales (Diferencia)", f"¢{ingreso_neto_anual:,.2f}")

    ingreso_bruto_mensual = ingreso_bruto_anual / cantidad_meses
    gastos_mensuales = gastos_brutos_anual / cantidad_meses
    ingreso_neto_mensual = ingreso_neto_anual / cantidad_meses

    col_pr1, col_pr2, col_pr3 = st.columns(3)
    with col_pr1:
        st.metric(f"Ingresos Brutos promedios mensuales (÷{cantidad_meses})", f"¢{ingreso_bruto_mensual:,.2f}")
    with col_pr2:
        st.metric(f"Gastos promedios mensuales (÷{cantidad_meses})", f"¢{gastos_mensuales:,.2f}")
    with col_pr3:
        st.metric(f"Ingresos Netos promedios mensuales (÷{cantidad_meses})", f"¢{ingreso_neto_mensual:,.2f}")

    ingreso_neto_letras = st.text_input("Ingreso Neto Promedio Mensual en Letras:", edit_data.get('ingreso_neto_letras', "Cuatrocientos Mil colones"))

    st.markdown("---")
    st.subheader("D. Lugar y Fecha de Emisión")
    col_e1, col_e2, col_e3, col_e4 = st.columns(4)
    with col_e1:
        ciudad_emision = st.text_input("Ciudad de Emisión:", edit_data.get('ciudad_emision', "San Pedro de Poás"))
    with col_e2:
        dia_emision = st.text_input("Día:", edit_data.get('dia_emision', "15"))
    with col_e3:
        mes_emision = st.text_input("Mes:", edit_data.get('mes_emision', "noviembre"))
    with col_e4:
        anio_emision = st.text_input("Año:", edit_data.get('anio_emision', "2026"))

    datos = {
        'destinatario': destinatario, 'tratamiento': tratamiento, 'nombre_persona': nombre_persona,
        'apellidos_persona': apellidos_persona, 'cedula': cedula, 'estado_civil': estado_civil,
        'inscrito_tributacion': inscrito_tributacion, 'regimen_tributario': regimen_tributario,
        'detalles_actividad': detalles_actividad, 'tiempo_actividad': tiempo_actividad,
        'direccion': direccion, 'documentos_revisados': documentos_revisados,
        'fecha_estudio_inicio': fecha_estudio_inicio, 'fecha_estudio_fin': fecha_estudio_fin,
        'cantidad_meses': int(cantidad_meses),
        'ingreso_bruto_anual': ingreso_bruto_anual, 'gastos_brutos_anual': gastos_brutos_anual,
        'ingreso_neto_anual': ingreso_neto_anual,
        'ingreso_bruto_mensual': ingreso_bruto_mensual, 'gastos_mensuales': gastos_mensuales,
        'ingreso_neto_mensual': ingreso_neto_mensual, 'ingreso_neto_letras': ingreso_neto_letras,
        'ciudad_emision': ciudad_emision, 'dia_emision': dia_emision,
        'mes_emision': mes_emision, 'anio_emision': anio_emision,
        'nombre_contador': nombre_contador, 'carne_contador': carne_contador,
        'telefono_bufete': telefono_bufete, 'ubicacion_bufete': ubicacion_bufete,
        'correo_bufete': correo_bufete, 'nota_gastos': nota_gastos
    }

    if edit_id:
        col_sv1, col_sv2 = st.columns(2)
        with col_sv1:
            if st.button(f"💾 Sobrescribir y Actualizar Registro #{edit_id}", type="primary"):
                buf_word = generar_docx_constancia(datos)
                buf_pdf = generar_pdf_constancia(datos)
                buf_excel = generar_hoja_trabajo_excel(datos, meses_custom)
                actualizar_en_historial(
                    edit_id, "Constancia de Ingresos", nombre_persona, cedula, destinatario,
                    ingreso_bruto_mensual, gastos_mensuales, ingreso_neto_mensual, datos, meses_custom,
                    buf_word.getvalue(), buf_pdf.getvalue(), buf_excel.getvalue()
                )
                st.session_state['constancia_lista'] = {
                    'docx': buf_word.getvalue(), 'pdf': buf_pdf.getvalue(), 'xlsx': buf_excel.getvalue(),
                    'nombre': nombre_persona.replace(' ', '_')
                }
                st.session_state['editando_registro'] = None
                st.success(f"✅ ¡Registro #{edit_id} actualizado correctamente!")
        with col_sv2:
            if st.button("➕ Guardar como un Nuevo Registro"):
                buf_word = generar_docx_constancia(datos)
                buf_pdf = generar_pdf_constancia(datos)
                buf_excel = generar_hoja_trabajo_excel(datos, meses_custom)
                guardar_en_historial(
                    "Constancia de Ingresos", nombre_persona, cedula, destinatario,
                    ingreso_bruto_mensual, gastos_mensuales, ingreso_neto_mensual, datos, meses_custom,
                    buf_word.getvalue(), buf_pdf.getvalue(), buf_excel.getvalue()
                )
                st.session_state['constancia_lista'] = {
                    'docx': buf_word.getvalue(), 'pdf': buf_pdf.getvalue(), 'xlsx': buf_excel.getvalue(),
                    'nombre': nombre_persona.replace(' ', '_')
                }
                st.session_state['editando_registro'] = None
                st.success("✅ ¡Guardado como nuevo registro en el Histórico!")
    else:
        if st.button("💾 Procesar, Guardar en Histórico y Habilitar Descargas", type="primary"):
            buf_word = generar_docx_constancia(datos)
            buf_pdf = generar_pdf_constancia(datos)
            buf_excel = generar_hoja_trabajo_excel(datos, meses_custom)

            guardar_en_historial(
                "Constancia de Ingresos", nombre_persona, cedula, destinatario,
                ingreso_bruto_mensual, gastos_mensuales, ingreso_neto_mensual, datos, meses_custom,
                buf_word.getvalue(), buf_pdf.getvalue(), buf_excel.getvalue()
            )
            st.session_state['constancia_lista'] = {
                'docx': buf_word.getvalue(),
                'pdf': buf_pdf.getvalue(),
                'xlsx': buf_excel.getvalue(),
                'nombre': nombre_persona.replace(' ', '_')
            }
            st.success("✅ ¡Documentos generados con encabezado profesional y respaldados en el Histórico!")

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

    edit_data_c = {}
    edit_meses_c = []
    edit_id_c = None
    if 'editando_registro' in st.session_state and st.session_state['editando_registro'] is not None:
        if "Certificación" in st.session_state['editando_registro']['tipo_documento']:
            edit_id_c = st.session_state['editando_registro']['id']
            edit_data_c = st.session_state['editando_registro']['datos']
            edit_meses_c = st.session_state['editando_registro']['meses']
            st.warning(f"✏️ **MODO EDICIÓN ACTIVO (Registro #{edit_id_c})**: Modifique los datos necesarios y presione el botón de guardar al final.")

    st.subheader("A. Datos de la Empresa / Contribuyente")
    col1, col2 = st.columns(2)
    with col1:
        destinatario = st.text_input("Destinatario:", edit_data_c.get('destinatario', "BAC"))
        nombre_empresa = st.text_input("Razón Social / Empresa:", edit_data_c.get('nombre_empresa', "MIRACOST SOCIEDAD DE RESPONSABILIDAD LIMITADA"))
        cedula_juridica = st.text_input("Cédula Jurídica / Física:", edit_data_c.get('cedula_juridica', "3-102-803062"))
        num_actividad = st.text_input("Nº Actividad Tributaria:", edit_data_c.get('num_actividad', "523102"))
        desc_actividad = st.text_input("Descripción Actividad:", edit_data_c.get('desc_actividad', "Venta al por menor de Cosméticos y Perfumes"))

    with col2:
        direccion = st.text_input("Dirección:", edit_data_c.get('direccion', "Heredia, Ulloa (Barreal) Ciudad Cariari, Los Arcos rotonda 7 casa 170"))
        fecha_inicio_actividad = st.text_input("Fecha Inicio Actividad:", edit_data_c.get('fecha_inicio_actividad', "06-11-2024"))
        tiempo_actividad = st.text_input("Tiempo de Actividad:", edit_data_c.get('tiempo_actividad', "11 meses"))
        regimen = st.text_input("Régimen Tributario:", edit_data_c.get('regimen', "simplificado"))

    st.markdown("---")
    st.subheader("B. Desglose Mensual para Hoja de Trabajo (Hasta 12 Meses)")
    default_cant_mc = int(edit_data_c.get('cantidad_meses', len(edit_meses_c) if edit_meses_c else 12))
    cantidad_meses_cert = st.number_input("Cantidad de meses que comprende el estudio:", min_value=1, max_value=12, value=default_cant_mc, step=1, key="cant_m_cert")
    nota_gastos = st.text_input(
        "Nota sobre principales gastos (Hoja de Trabajo):",
        edit_data_c.get('nota_gastos', "Los principales gastos están conformados por combustible, utiles de oficina, teléfono y administrativos"),
        key="nota_cert"
    )

    meses_custom_cert = []
    suma_ingresos_cert = 0.0
    suma_gastos_cert = 0.0

    col_m1, col_m2 = st.columns(2)
    for idx in range(int(cantidad_meses_cert)):
        if idx < len(edit_meses_c):
            m_default = edit_meses_c[idx].get('mes', meses_nombres_def[idx])
            ing_default = float(edit_meses_c[idx].get('ingreso', 199985.20))
            gas_default = float(edit_meses_c[idx].get('gasto', 58372.00))
        else:
            m_default = meses_nombres_def[idx]
            ing_default = 199985.20
            gas_default = 58372.00

        col_target = col_m1 if idx < 6 else col_m2
        with col_target:
            with st.container(border=True):
                c_mes_nom, c_mes_ing, c_mes_gas = st.columns([1.2, 1.4, 1.4])
                with c_mes_nom:
                    nom_m = st.text_input(f"Mes {idx+1}", value=m_default, key=f"cert_nom_{edit_id_c}_{idx}")
                with c_mes_ing:
                    ing_m = st.number_input("Ingresos (¢)", value=ing_default, step=1000.0, key=f"cert_ing_{edit_id_c}_{idx}")
                with c_mes_gas:
                    gas_m = st.number_input("Gastos (¢)", value=gas_default, step=1000.0, key=f"cert_gas_{edit_id_c}_{idx}")
                meses_custom_cert.append({'mes': nom_m, 'ingreso': ing_m, 'gasto': gas_m})
                suma_ingresos_cert += ing_m
                suma_gastos_cert += gas_m

    st.caption(f"💡 Suma acumulada en la tabla mensual: **Ingresos ¢{suma_ingresos_cert:,.2f}** | **Gastos ¢{suma_gastos_cert:,.2f}** | **Neto ¢{(suma_ingresos_cert - suma_gastos_cert):,.2f}**")

    st.markdown("---")
    st.subheader("C. Período del Estudio y Montos para el Reporte")
    col_f1, col_f2 = st.columns(2)
    with col_f1:
        fecha_estudio_inicio = st.text_input("Fecha inicio del estudio:", edit_data_c.get('fecha_estudio_inicio', "01 de enero de 2025"), key="f_ini_cert")
    with col_f2:
        fecha_estudio_fin = st.text_input("Fecha fin del estudio:", edit_data_c.get('fecha_estudio_fin', "31 de diciembre de 2025"), key="f_fin_cert")

    col_an1, col_an2, col_an3 = st.columns(3)
    with col_an1:
        val_ibac = float(edit_data_c['ingreso_bruto_anual']) if 'ingreso_bruto_anual' in edit_data_c and edit_id_c else float(suma_ingresos_cert)
        ingreso_bruto_anual = st.number_input("Ingresos Brutos anuales (¢):", value=val_ibac, step=10000.0, key="iba_cert")
    with col_an2:
        val_gbac = float(edit_data_c['gastos_brutos_anual']) if 'gastos_brutos_anual' in edit_data_c and edit_id_c else float(suma_gastos_cert)
        gastos_brutos_anual = st.number_input("Gastos Brutos anuales (¢):", value=val_gbac, step=10000.0, key="gba_cert")
    with col_an3:
        ingreso_neto_anual = ingreso_bruto_anual - gastos_brutos_anual
        st.metric("Ingresos Netos anuales (Diferencia)", f"¢{ingreso_neto_anual:,.2f}")

    ingreso_bruto_mensual = ingreso_bruto_anual / cantidad_meses_cert
    gastos_mensuales = gastos_brutos_anual / cantidad_meses_cert
    ingreso_neto_mensual = ingreso_neto_anual / cantidad_meses_cert

    col_pr1, col_pr2, col_pr3 = st.columns(3)
    with col_pr1:
        st.metric(f"Ingresos Brutos promedios mensuales (÷{cantidad_meses_cert})", f"¢{ingreso_bruto_mensual:,.2f}")
    with col_pr2:
        st.metric(f"Gastos promedios mensuales (÷{cantidad_meses_cert})", f"¢{gastos_mensuales:,.2f}")
    with col_pr3:
        st.metric(f"Ingresos Netos promedios mensuales (÷{cantidad_meses_cert})", f"¢{ingreso_neto_mensual:,.2f}")

    col_a, col_b = st.columns(2)
    with col_a:
        ingreso_bruto_letras = st.text_input("Ingreso Bruto Promedio Mensual en Letras:", edit_data_c.get('ingreso_bruto_letras', "Ciento Noventa y nueve mil novecientos ochenta y cinco con 20/100"))
    with col_b:
        ingreso_neto_letras = st.text_input("Ingreso Neto Promedio Mensual en Letras:", edit_data_c.get('ingreso_neto_letras', "Ciento cuarenta y un mil seiscientos trece con 20/100"))

    st.markdown("---")
    st.subheader("D. Lugar y Fecha de Emisión")
    col_c, col_d, col_e, col_f = st.columns(4)
    with col_c:
        ciudad_emision = st.text_input("Ciudad de Emisión:", edit_data_c.get('ciudad_emision', "San Pedro de Poás"))
    with col_d:
        dia_emision = st.text_input("Día:", edit_data_c.get('dia_emision', "06"))
    with col_e:
        mes_emision = st.text_input("Mes:", edit_data_c.get('mes_emision', "Setiembre"))
    with col_f:
        anio_emision = st.text_input("Año:", edit_data_c.get('anio_emision', "2026"))

    datos = {
        'destinatario': destinatario, 'nombre_empresa': nombre_empresa, 'cedula_juridica': cedula_juridica,
        'num_actividad': num_actividad, 'desc_actividad': desc_actividad, 'direccion': direccion,
        'fecha_inicio_actividad': fecha_inicio_actividad, 'tiempo_actividad': tiempo_actividad,
        'regimen': regimen, 'fecha_estudio_inicio': fecha_estudio_inicio, 'fecha_estudio_fin': fecha_estudio_fin,
        'cantidad_meses': int(cantidad_meses_cert),
        'ingreso_bruto_anual': ingreso_bruto_anual, 'gastos_brutos_anual': gastos_brutos_anual,
        'ingreso_neto_anual': ingreso_neto_anual,
        'ingreso_bruto_mensual': ingreso_bruto_mensual, 'gastos_mensuales': gastos_mensuales,
        'ingreso_neto_mensual': ingreso_neto_mensual,
        'ingreso_bruto_letras': ingreso_bruto_letras, 'ingreso_neto_letras': ingreso_neto_letras,
        'ciudad_emision': ciudad_emision, 'dia_emision': dia_emision, 'mes_emision': mes_emision,
        'anio_emision': anio_emision, 'nombre_contador': nombre_contador, 'carne_contador': carne_contador,
        'telefono_bufete': telefono_bufete, 'ubicacion_bufete': ubicacion_bufete,
        'correo_bufete': correo_bufete, 'nota_gastos': nota_gastos
    }

    if edit_id_c:
        col_svc1, col_svc2 = st.columns(2)
        with col_svc1:
            if st.button(f"💾 Sobrescribir y Actualizar Registro #{edit_id_c}", type="primary"):
                buf_word = generar_docx_certificacion(datos)
                buf_pdf = generar_pdf_certificacion(datos)
                buf_excel = generar_hoja_trabajo_excel(datos, meses_custom_cert)
                actualizar_en_historial(
                    edit_id_c, "Certificación de Ingresos", nombre_empresa, cedula_juridica, destinatario,
                    ingreso_bruto_mensual, gastos_mensuales, ingreso_neto_mensual, datos, meses_custom_cert,
                    buf_word.getvalue(), buf_pdf.getvalue(), buf_excel.getvalue()
                )
                st.session_state['certificacion_lista'] = {
                    'docx': buf_word.getvalue(), 'pdf': buf_pdf.getvalue(), 'xlsx': buf_excel.getvalue(),
                    'nombre': nombre_empresa.replace(' ', '_')
                }
                st.session_state['editando_registro'] = None
                st.success(f"✅ ¡Registro #{edit_id_c} actualizado correctamente!")
        with col_svc2:
            if st.button("➕ Guardar como un Nuevo Registro"):
                buf_word = generar_docx_certificacion(datos)
                buf_pdf = generar_pdf_certificacion(datos)
                buf_excel = generar_hoja_trabajo_excel(datos, meses_custom_cert)
                guardar_en_historial(
                    "Certificación de Ingresos", nombre_empresa, cedula_juridica, destinatario,
                    ingreso_bruto_mensual, gastos_mensuales, ingreso_neto_mensual, datos, meses_custom_cert,
                    buf_word.getvalue(), buf_pdf.getvalue(), buf_excel.getvalue()
                )
                st.session_state['certificacion_lista'] = {
                    'docx': buf_word.getvalue(), 'pdf': buf_pdf.getvalue(), 'xlsx': buf_excel.getvalue(),
                    'nombre': nombre_empresa.replace(' ', '_')
                }
                st.session_state['editando_registro'] = None
                st.success("✅ ¡Guardado como nuevo registro en el Histórico!")
    else:
        if st.button("💾 Procesar, Guardar en Histórico y Habilitar Descargas", type="primary"):
            buf_word = generar_docx_certificacion(datos)
            buf_pdf = generar_pdf_certificacion(datos)
            buf_excel = generar_hoja_trabajo_excel(datos, meses_custom_cert)

            guardar_en_historial(
                "Certificación de Ingresos", nombre_empresa, cedula_juridica, destinatario,
                ingreso_bruto_mensual, gastos_mensuales, ingreso_neto_mensual, datos, meses_custom_cert,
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
    st.info("Consulte todos los documentos generados, edítelos para corregir cualquier dato, descárguelos en Word/PDF/Excel o exporte un respaldo completo.")

    col_bkp1, col_bkp2 = st.columns([2, 1])
    with col_bkp1:
        st.subheader("📦 Exportar Respaldo Completo (Backup)")
        st.write("Descargue una carpeta comprimida (.ZIP) con la base de datos, el logo y todos los archivos en Word, PDF y Excel.")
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
                    c1, c2, c3, c4 = st.columns([2.8, 1.8, 1.8, 3.6])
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
                            b1, b2, b3, b4 = st.columns(4)
                            with b1:
                                st.download_button("📄 Word", b_docx, f"{pref}_{safe_n}.docx", key=f"h_w_{reg_id}")
                            with b2:
                                st.download_button("📕 PDF", b_pdf, f"{pref}_{safe_n}.pdf", key=f"h_p_{reg_id}")
                            with b3:
                                st.download_button("📊 Excel", b_xlsx, f"Hoja_Trabajo_{safe_n}.xlsx", key=f"h_x_{reg_id}")
                            with b4:
                                if st.button("✏️ Editar", key=f"h_ed_{reg_id}"):
                                    datos_reg = obtener_datos_completos_registro(reg_id)
                                    if datos_reg:
                                        st.session_state['editando_registro'] = datos_reg
                                        st.rerun()
                    st.divider()
