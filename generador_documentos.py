import os
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

def crear_certificacion_ingresos(datos, ruta_salida):
    """Genera Certificación de Ingresos para empresas/régimen simplificado."""
    doc = Document()
    
    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)

    # Encabezado
    p_titulo = doc.add_paragraph()
    run_titulo = p_titulo.add_run("CERTIFICACION DE INGRESOS")
    run_titulo.bold = True
    run_titulo.font.size = Pt(12)
    p_titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Destinatario
    p_dest = doc.add_paragraph()
    p_dest.add_run("Señores\n").bold = True
    p_dest.add_run(f"{datos['destinatario']}")

    # Textos legales y párrafos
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

    # Tabla resumen de ingresos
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

    # Párrafo final y Ley 7786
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

    # Firma
    p_firma = doc.add_paragraph()
    p_firma.add_run(f"Lic {datos['nombre_contador']}\nContador Privado Incorporado\nNúmero de carné {datos['carne_contador']}")

    doc.save(ruta_salida)


def crear_constancia_ingresos(datos, ruta_salida):
    """Genera Constancia de Ingresos para actividades informales / personas físicas."""
    doc = Document()
    
    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)

    # Encabezado
    p_titulo = doc.add_paragraph()
    run_titulo = p_titulo.add_run("CONSTANCIA DE INGRESOS")
    run_titulo.bold = True
    run_titulo.font.size = Pt(12)
    p_titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Destinatario
    p_dest = doc.add_paragraph()
    p_dest.add_run("Señores\n").bold = True
    p_dest.add_run(f"{datos['destinatario']}")

    # Cuerpo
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

    # Tabla resumen
    table = doc.add_table(rows=3, cols=2)
    table.alignment = WD_ALIGN_PARAGRAPH.CENTER
    filas = [
        ("INGRESO TOTAL MENSUAL", f"¢ {datos['ingreso_bruto']:,.2f}"),
        ("COSTOS Y GASTOS MENSUALES", f"{datos['gastos']:,.2f}"),
        ("INGRESO PROMEDIO MENSUAL, NETO", f"¢{datos['ingreso_neto']:,.2f}")
    ]
    for i, (concepto, monto) in enumerate(filas):
        row = table.rows[i]
        row.cells[0].paragraphs[0].add_run(concepto).bold = True
        p2 = row.cells[1].paragraphs[0]
        p2.add_run(monto).bold = True
        p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    doc.add_paragraph()

    # Cierre y firma con Timbre Ley 6614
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

    doc.save(ruta_salida)
