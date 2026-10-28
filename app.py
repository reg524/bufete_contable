import streamlit as st
import io
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

st.set_page_config(page_title="Bufete Contable", page_icon="⚖️", layout="wide")

# ==========================================
# 1. FUNCIÓN: GENERAR HOJA DE TRABAJO EXCEL
# ==========================================
def generar_hoja_trabajo_excel(datos, meses_data):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Hoja de Trabajo"
    ws.views.sheetView[0].showGridLines = True

    # Ancho de columnas idéntico al modelo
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

    # --- ENCABEZADO ---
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

    # --- TABLA DE MESES ---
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

    # --- FILA DE TOTALES CON FÓRMULAS ---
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

    # Sub-encabezados
    r_sub = totales_row + 1
    ws.cell(row=r_sub, column=4, value="INGRESO BRUTO").font = font_bold
    ws.cell(row=r_sub, column=4).alignment = align_center
    ws.cell(row=r_sub, column=4).border = Border(top=border_thin, bottom=border_thin)

    ws.cell(row=r_sub, column=5, value="GASTO NETO").font = font_bold
    ws.cell(row=r_sub, column=5).alignment = align_center
    ws.cell(row=r_sub, column=5).border = Border(top=border_thin, bottom=border_thin)

    # Promedio mensual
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

    # Promedio mensual neto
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

    # Nota de principales gastos
    r_nota = r_neto + 2
    ws.merge_cells(start_row=r_nota, start_column=2, end_row=r_nota, end_column=6)
    nota_txt = datos.get('nota_gastos', "Los principales gastos están conformados por combustible, utiles de oficina, teléfono y administrativos")
    ws.cell(row=r_nota, column=2, value=nota_txt).font = Font(name='Calibri', size=11, bold=False)

    # Firma del contador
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
# 2. FUNCIONES: GENERAR DOCUMENTOS WORD (.DOCX)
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


# ==========================================
# 3. INTERFAZ GRÁFICA STREAMLIT
# ==========================================
st.sidebar.title("Módulos del Sistema")
opcion = st.sidebar.radio(
    "Seleccione el Menú:",
    ("1. Elaboración de Constancia de Salarios / Ingresos", "2. Certificación de Ingresos")
)

st.sidebar.markdown("---")
nombre_contador = st.sidebar.text_input("Nombre del Contador:", "Roy Franklin Esquivel Gonzalez")
carne_contador = st.sidebar.text_input("Número de Carné:", "8788")

# Lista estándar de 12 meses
meses_nombres_def = [
    'Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
    'Julio', 'Agosto', 'Setiembre', 'Octubre', 'Noviembre', 'Diciembre'
]

# --- MÓDULO 1 ---
if opcion == "1. Elaboración de Constancia de Salarios / Ingresos":
    st.title("1. Elaboración de Constancia de Salarios / Ingresos")
    st.info("Generación de constancias e Hoja de Trabajo Excel para actividades informales e independientes.")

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

    col_btn1, col_btn2 = st.columns(2)
    with col_btn1:
        buf_word = generar_docx_constancia(datos)
        st.download_button(
            label="📄 Descargar Constancia Word (.docx)",
            data=buf_word,
            file_name=f"Constancia_Ingresos_{nombre_persona.replace(' ', '_')}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary"
        )
    with col_btn2:
        buf_excel = generar_hoja_trabajo_excel(datos, meses_custom)
        st.download_button(
            label="📊 Descargar Hoja de Trabajo Excel (.xlsx)",
            data=buf_excel,
            file_name=f"Hoja_de_Trabajo_{nombre_persona.replace(' ', '_')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="secondary"
        )

# --- MÓDULO 2 ---
else:
    st.title("2. Certificación de Ingresos")
    st.info("Generación de certificaciones e Hoja de Trabajo Excel para empresas y régimen simplificado.")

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

    col_btn1, col_btn2 = st.columns(2)
    with col_btn1:
        buf_word = generar_docx_certificacion(datos)
        st.download_button(
            label="📄 Descargar Certificación Word (.docx)",
            data=buf_word,
            file_name=f"Certificacion_Ingresos_{nombre_empresa.replace(' ', '_')}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary"
        )
    with col_btn2:
        buf_excel = generar_hoja_trabajo_excel(datos, meses_custom)
        st.download_button(
            label="📊 Descargar Hoja de Trabajo Excel (.xlsx)",
            data=buf_excel,
            file_name=f"Hoja_de_Trabajo_{nombre_empresa.replace(' ', '_')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="secondary"
        )
