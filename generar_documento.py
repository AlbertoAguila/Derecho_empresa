#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Generador del trabajo académico: Constitución de Cuatro Ases Ingeniería, S.L.
Universidad Loyola — Derecho de la Empresa — Curso 2025/26
Prof. Pedro MARTÍN MOLINA
"""

from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

def set_cell_background(cell, color_hex):
    """Set background color of a table cell."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), color_hex)
    tcPr.append(shd)

def set_cell_borders(table):
    """Add borders to all cells in a table."""
    for row in table.rows:
        for cell in row.cells:
            tc = cell._tc
            tcPr = tc.get_or_add_tcPr()
            tcBorders = OxmlElement('w:tcBorders')
            for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
                border = OxmlElement(f'w:{border_name}')
                border.set(qn('w:val'), 'single')
                border.set(qn('w:sz'), '4')
                border.set(qn('w:space'), '0')
                border.set(qn('w:color'), '2C3E50')
                tcBorders.append(border)
            tcPr.append(tcBorders)

def add_page_break(doc):
    doc.add_page_break()

def style_heading(paragraph, level=1):
    run = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
    if level == 1:
        run.font.size = Pt(16)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0x1A, 0x5C, 0x96)  # azul oscuro
    elif level == 2:
        run.font.size = Pt(13)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0x2E, 0x86, 0xAB)
    elif level == 3:
        run.font.size = Pt(11)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0x34, 0x49, 0x5E)

def add_styled_paragraph(doc, text, bold=False, italic=False, size=11,
                          color=None, align=WD_ALIGN_PARAGRAPH.LEFT,
                          space_before=0, space_after=6):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    if color:
        run.font.color.rgb = color
    return p

def add_body(doc, text, space_after=6):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.left_indent = Cm(0)
    run = p.add_run(text)
    run.font.size = Pt(11)
    run.font.name = 'Calibri'
    return p

def add_bullet(doc, text, level=0):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.left_indent = Cm(0.5 + level * 0.5)
    p.paragraph_format.space_after = Pt(3)
    run = p.add_run(text)
    run.font.size = Pt(10.5)
    run.font.name = 'Calibri'
    return p

def add_section_heading(doc, number, title, level=1):
    if level == 1:
        p = doc.add_heading('', level=1)
        p.clear()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(18)
        p.paragraph_format.space_after = Pt(8)
        run = p.add_run(f"{number}. {title}")
        run.font.size = Pt(15)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0x1A, 0x5C, 0x96)
        run.font.name = 'Calibri'
    elif level == 2:
        p = doc.add_heading('', level=2)
        p.clear()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(6)
        run = p.add_run(f"{number} {title}")
        run.font.size = Pt(13)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0x2E, 0x86, 0xAB)
        run.font.name = 'Calibri'
    elif level == 3:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run(f"{number} {title}")
        run.font.size = Pt(11.5)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0x34, 0x49, 0x5E)
        run.font.name = 'Calibri'
    return p

def create_table_header(table, headers, bg_color='1A5C96'):
    row = table.rows[0]
    for i, header in enumerate(headers):
        cell = row.cells[i]
        cell.text = ''
        run = cell.paragraphs[0].add_run(header)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        run.font.size = Pt(10)
        run.font.name = 'Calibri'
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_background(cell, bg_color)

def fill_table_row(table, row_idx, values, bold=False, bg_color=None, center_cols=None):
    row = table.rows[row_idx]
    center_cols = center_cols or []
    for i, val in enumerate(values):
        cell = row.cells[i]
        cell.text = ''
        run = cell.paragraphs[0].add_run(val)
        run.font.size = Pt(10)
        run.font.name = 'Calibri'
        run.font.bold = bold
        if i in center_cols:
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        else:
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        if bg_color:
            set_cell_background(cell, bg_color)

def generate_document():
    doc = Document()

    # ── PAGE SETUP ──────────────────────────────────────────────────────────
    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(3)
    section.right_margin = Cm(2.5)
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)

    # Default font
    doc.styles['Normal'].font.name = 'Calibri'
    doc.styles['Normal'].font.size = Pt(11)

    # ════════════════════════════════════════════════════════════════════════
    # PORTADA
    # ════════════════════════════════════════════════════════════════════════
    doc.add_paragraph()
    doc.add_paragraph()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("UNIVERSIDAD LOYOLA")
    run.font.size = Pt(14)
    run.font.bold = True
    run.font.color.rgb = RGBColor(0x1A, 0x5C, 0x96)
    run.font.name = 'Calibri'

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("MÁSTER EN INGENIERÍA")
    run.font.size = Pt(12)
    run.font.bold = True
    run.font.name = 'Calibri'

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Derecho de la Empresa — Curso 2025/2026")
    run.font.size = Pt(11)
    run.font.name = 'Calibri'
    run.font.italic = True

    doc.add_paragraph()
    doc.add_paragraph()
    doc.add_paragraph()

    # Línea decorativa
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("━" * 55)
    run.font.color.rgb = RGBColor(0x1A, 0x5C, 0x96)
    run.font.size = Pt(10)

    doc.add_paragraph()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("CONSTITUCIÓN DE UNA SOCIEDAD MERCANTIL")
    run.font.size = Pt(20)
    run.font.bold = True
    run.font.color.rgb = RGBColor(0x1A, 0x5C, 0x96)
    run.font.name = 'Calibri'

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Cuatro Ases Ingeniería, S.L.")
    run.font.size = Pt(18)
    run.font.bold = True
    run.font.color.rgb = RGBColor(0xD4, 0x5B, 0x00)
    run.font.name = 'Calibri'

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Consultoría de Ingeniería · CNAE 7112 · Sevilla")
    run.font.size = Pt(12)
    run.font.italic = True
    run.font.name = 'Calibri'

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("━" * 55)
    run.font.color.rgb = RGBColor(0x1A, 0x5C, 0x96)
    run.font.size = Pt(10)

    doc.add_paragraph()
    doc.add_paragraph()
    doc.add_paragraph()

    # Datos socios
    table_portada = doc.add_table(rows=6, cols=2)
    table_portada.alignment = WD_TABLE_ALIGNMENT.CENTER
    table_portada.style = 'Table Grid'

    datos = [
        ("Emilio Gordillo García", "25% — 750 participaciones"),
        ("Alberto Águila Prieto", "25% — 750 participaciones"),
        ("Liberto Farfante López", "25% — 750 participaciones"),
        ("Juan Mantero Clavero", "25% — 750 participaciones"),
    ]

    header_row = table_portada.rows[0]
    for cell, txt in zip(header_row.cells, ["SOCIOS FUNDADORES", "PARTICIPACIÓN SOCIAL"]):
        cell.text = ''
        r = cell.paragraphs[0].add_run(txt)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        r.font.size = Pt(10)
        r.font.name = 'Calibri'
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_cell_background(cell, '1A5C96')

    for i, (socio, part) in enumerate(datos, 1):
        row = table_portada.rows[i]
        row.cells[0].text = ''
        run1 = row.cells[0].paragraphs[0].add_run(socio)
        run1.font.size = Pt(10)
        run1.font.name = 'Calibri'
        row.cells[1].text = ''
        run2 = row.cells[1].paragraphs[0].add_run(part)
        run2.font.size = Pt(10)
        run2.font.name = 'Calibri'
        row.cells[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        if i % 2 == 0:
            set_cell_background(row.cells[0], 'EAF2FF')
            set_cell_background(row.cells[1], 'EAF2FF')

    # Capital social row
    row5 = table_portada.rows[5]
    row5.cells[0].text = ''
    r = row5.cells[0].paragraphs[0].add_run("Capital Social Total")
    r.font.bold = True
    r.font.size = Pt(10)
    r.font.name = 'Calibri'
    row5.cells[1].text = ''
    r2 = row5.cells[1].paragraphs[0].add_run("12.000,00 € (3.000 participaciones a 4,00 €/u)")
    r2.font.bold = True
    r2.font.size = Pt(10)
    r2.font.name = 'Calibri'
    row5.cells[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_cell_background(row5.cells[0], 'D5E8F7')
    set_cell_background(row5.cells[1], 'D5E8F7')

    set_cell_borders(table_portada)

    doc.add_paragraph()
    doc.add_paragraph()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Profesor: Pedro MARTÍN MOLINA")
    run.font.size = Pt(11)
    run.font.bold = True
    run.font.name = 'Calibri'

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Sevilla, abril de 2026")
    run.font.size = Pt(11)
    run.font.name = 'Calibri'

    # ════════════════════════════════════════════════════════════════════════
    # ÍNDICE
    # ════════════════════════════════════════════════════════════════════════
    add_page_break(doc)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("ÍNDICE")
    run.font.size = Pt(16)
    run.font.bold = True
    run.font.color.rgb = RGBColor(0x1A, 0x5C, 0x96)
    run.font.name = 'Calibri'

    doc.add_paragraph()

    indice = [
        ("1.", "Introducción", "3"),
        ("2.", "Descripción de la empresa", "4"),
        ("3.", "Análisis y elección de la forma jurídica", "5"),
        ("   3.1.", "Formas jurídicas consideradas", "5"),
        ("   3.2.", "Tabla comparativa", "6"),
        ("   3.3.", "Justificación de la elección: Sociedad de Responsabilidad Limitada", "7"),
        ("4.", "Socios, aportaciones y distribución de participaciones", "8"),
        ("5.", "Órganos de gobierno y responsabilidades", "9"),
        ("6.", "Trámites de constitución paso a paso", "10"),
        ("   6.1.", "Denominación social y dominio web", "10"),
        ("   6.2.", "Certificación negativa del RMC", "10"),
        ("   6.3.", "Apertura de cuenta bancaria y desembolso del capital", "11"),
        ("   6.4.", "Escritura pública de constitución ante notario", "11"),
        ("   6.5.", "Liquidación del ITPAJD (Operaciones Societarias)", "12"),
        ("   6.6.", "Inscripción en el Registro Mercantil de Sevilla", "12"),
        ("   6.7.", "Obtención del CIF definitivo (Modelo 036 — AEAT)", "12"),
        ("   6.8.", "Alta en el IAE (Modelo 036 — AEAT)", "13"),
        ("   6.9.", "Registro Mercantil: libros y apertura", "13"),
        ("   6.10.", "Seguridad Social: RETA y afiliación", "13"),
        ("   6.11.", "Alta de contratos de trabajo (SEPE)", "14"),
        ("   6.12.", "Registro de signos distintivos — OEPM", "14"),
        ("7.", "Obligaciones fiscales y contables recurrentes", "15"),
        ("   7.1.", "Impuesto sobre Sociedades (IS)", "15"),
        ("   7.2.", "Impuesto sobre el Valor Añadido (IVA)", "15"),
        ("   7.3.", "Régimen Especial de Trabajadores Autónomos (RETA)", "16"),
        ("   7.4.", "Libros y contabilidad mercantil", "16"),
        ("   7.5.", "Protección de datos — RGPD/LOPDGDD", "17"),
        ("   7.6.", "Prevención de Riesgos Laborales (PRL)", "17"),
        ("   7.7.", "Compliance y prevención del blanqueo de capitales", "18"),
        ("8.", "Costes estimados de constitución", "19"),
        ("9.", "Cronograma de constitución", "20"),
        ("10.", "Conclusiones", "21"),
        ("11.", "Bibliografía y fuentes", "22"),
    ]

    for num, titulo, pag in indice:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.space_before = Pt(1)
        tab_stop = p.paragraph_format.tab_stops
        run = p.add_run(f"{num}\t{titulo}")
        run.font.size = Pt(10.5)
        run.font.name = 'Calibri'
        if num in ["1.", "2.", "3.", "4.", "5.", "6.", "7.", "8.", "9.", "10.", "11."]:
            run.font.bold = True

    # ════════════════════════════════════════════════════════════════════════
    # SECCIÓN 1: INTRODUCCIÓN
    # ════════════════════════════════════════════════════════════════════════
    add_page_break(doc)
    add_section_heading(doc, "1", "INTRODUCCIÓN", level=1)

    add_body(doc, "El presente trabajo académico tiene por objeto el análisis jurídico-mercantil y la planificación práctica de la constitución de una sociedad de consultoría de ingeniería en España. La empresa objeto de estudio es Cuatro Ases Ingeniería, S.L., integrada por cuatro socios fundadores con participación igualitaria del 25% y domicilio social en la ciudad de Sevilla.")

    add_body(doc, "El trabajo se estructura siguiendo el proceso real de constitución de una sociedad de responsabilidad limitada (SRL/SL) en España, conforme a lo establecido en el Real Decreto Legislativo 1/2010, de 2 de julio, por el que se aprueba el Texto Refundido de la Ley de Sociedades de Capital (TRLSC), así como la legislación complementaria y los procedimientos administrativos vigentes en 2026.")

    add_body(doc, "La actividad principal de la sociedad es la consultoría de ingeniería, clasificada bajo el Código Nacional de Actividades Económicas (CNAE) 7112 — Servicios técnicos de ingeniería y otras actividades relacionadas con el asesoramiento técnico. Esta actividad tiene especial relevancia en el marco de la transición energética y la transformación digital del tejido industrial español, sectores en los que la demanda de servicios de ingeniería especializada se encuentra en plena expansión.")

    add_body(doc, "La metodología empleada combina el análisis de la legislación mercantil, fiscal y laboral vigente con la consulta de fuentes oficiales (CIRCE/PAE, Agencia Tributaria, Registro Mercantil Central, Junta de Andalucía y Boletín Oficial del Estado), y los contenidos teóricos de la asignatura Derecho de la Empresa del Máster en Ingeniería de la Universidad Loyola.")

    add_section_heading(doc, "1.1", "Objetivos del trabajo", level=2)

    add_bullet(doc, "Seleccionar la forma jurídica óptima para Cuatro Ases Ingeniería mediante análisis comparativo fundamentado en la legislación vigente.")
    add_bullet(doc, "Describir de forma ordenada y cronológica todos los trámites administrativos necesarios para la constitución de la sociedad.")
    add_bullet(doc, "Identificar las obligaciones fiscales, contables, laborales y de compliance que la sociedad deberá atender desde el inicio de su actividad.")
    add_bullet(doc, "Cuantificar los costes estimados de constitución y elaborar un cronograma realista de ejecución.")
    add_bullet(doc, "Aplicar los conocimientos adquiridos en la asignatura a un supuesto práctico real y contextualizado en Sevilla.")

    # ════════════════════════════════════════════════════════════════════════
    # SECCIÓN 2: DESCRIPCIÓN DE LA EMPRESA
    # ════════════════════════════════════════════════════════════════════════
    add_page_break(doc)
    add_section_heading(doc, "2", "DESCRIPCIÓN DE LA EMPRESA", level=1)

    add_body(doc, "Cuatro Ases Ingeniería, S.L. es una empresa de nueva creación dedicada a la prestación de servicios de consultoría técnica e ingeniería para clientes tanto del sector privado como del sector público. La denominación social refleja la unión de cuatro profesionales de la ingeniería —los cuatro «ases»— con el objetivo de ofrecer soluciones integrales de consultoría en proyectos de infraestructura, energía, medioambiente e industria.")

    # Tabla ficha empresa
    add_section_heading(doc, "2.1", "Ficha identificativa de la sociedad", level=2)

    ficha_data = [
        ("Denominación social", "Cuatro Ases Ingeniería, S.L."),
        ("Forma jurídica", "Sociedad de Responsabilidad Limitada (SRL/SL)"),
        ("Domicilio social", "Sevilla (Andalucía, España)"),
        ("Actividad principal", "Consultoría de ingeniería y asesoramiento técnico"),
        ("CNAE", "7112 — Servicios técnicos de ingeniería y otras actividades relacionadas"),
        ("Capital social", "12.000,00 euros (íntegramente desembolsado)"),
        ("Número de participaciones", "3.000 participaciones a valor nominal de 4,00 € cada una"),
        ("Número de socios", "4 socios fundadores con participación igualitaria (25% c/u)"),
        ("Régimen fiscal", "Impuesto sobre Sociedades (IS) — Ley 27/2014; tipo reducido 15% primeros 2 períodos"),
        ("Régimen IVA", "Régimen general — tipo 21% (consultoría a empresas)"),
        ("RETA", "Los 4 socios con participación >25% + administración activa → alta obligatoria"),
        ("Idioma de los estatutos", "Español"),
        ("Año de constitución", "2026"),
    ]

    t = doc.add_table(rows=len(ficha_data)+1, cols=2)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.style = 'Table Grid'

    create_table_header(t, ["PARÁMETRO", "DATOS DE CUATRO ASES INGENIERÍA, S.L."])

    for i, (param, dato) in enumerate(ficha_data, 1):
        row = t.rows[i]
        row.cells[0].text = ''
        r1 = row.cells[0].paragraphs[0].add_run(param)
        r1.font.bold = True
        r1.font.size = Pt(10)
        r1.font.name = 'Calibri'
        row.cells[1].text = ''
        r2 = row.cells[1].paragraphs[0].add_run(dato)
        r2.font.size = Pt(10)
        r2.font.name = 'Calibri'
        if i % 2 == 0:
            set_cell_background(row.cells[0], 'EAF2FF')
            set_cell_background(row.cells[1], 'EAF2FF')

    set_cell_borders(t)
    doc.add_paragraph()

    add_section_heading(doc, "2.2", "Objeto social y mercado objetivo", level=2)
    add_body(doc, "El objeto social de Cuatro Ases Ingeniería, S.L. comprende la prestación de servicios de consultoría técnica en las siguientes áreas: (i) ingeniería de proyectos industriales y de infraestructuras; (ii) auditorías técnicas y due diligence de instalaciones; (iii) eficiencia energética y sostenibilidad; (iv) redacción y dirección de proyectos conforme a normativa técnica; y (v) asesoramiento en licitaciones y contratación pública.")

    add_body(doc, "El mercado objetivo incluye empresas industriales, promotoras inmobiliarias, administraciones públicas de la Comunidad Autónoma de Andalucía y entidades privadas con sede en Sevilla y área metropolitana, con potencial de expansión nacional a través del sistema de contratación pública.")

    # ════════════════════════════════════════════════════════════════════════
    # SECCIÓN 3: ANÁLISIS Y ELECCIÓN DE LA FORMA JURÍDICA
    # ════════════════════════════════════════════════════════════════════════
    add_page_break(doc)
    add_section_heading(doc, "3", "ANÁLISIS Y ELECCIÓN DE LA FORMA JURÍDICA", level=1)

    add_section_heading(doc, "3.1", "Formas jurídicas consideradas", level=2)

    add_body(doc, "Para la constitución de Cuatro Ases Ingeniería se han evaluado cuatro formas jurídicas compatibles con la actividad de consultoría y con un número de cuatro socios:")

    add_bullet(doc, "Comunidad de Bienes (CB): Regulada en los arts. 392-406 del Código Civil. Admite cualquier número de comuneros, no requiere capital mínimo ni escritura pública obligatoria, y puede constituirse mediante acuerdo verbal o escrito.")
    add_bullet(doc, "Sociedad Civil (SC): Regulada en los arts. 1.665-1.708 del Código Civil (CC) y art. 1 del Código de Comercio (CCom). Puede tener objeto mercantil con personalidad jurídica propia si se inscriben sus pactos en el Registro Mercantil.")
    add_bullet(doc, "Sociedad de Responsabilidad Limitada (SL): Regulada en el TRLSC (RDLeg 1/2010), arts. 1-53 y 86-310. Capital mínimo 3.000 € desde la Ley 18/2022 (\"Crea y Crece\"), aunque la reforma permite constitución desde 1 €.")
    add_bullet(doc, "Sociedad Limitada Profesional (SLP): Regulada en la Ley 2/2007, de 15 de marzo, de Sociedades Profesionales (LSP), modificada por LO 1/2025. Requiere que el objeto social sea el ejercicio de actividades profesionales colegiadas, con al menos el 75% del capital y derechos de voto en manos de socios profesionales.")

    add_section_heading(doc, "3.2", "Tabla comparativa de formas jurídicas", level=2)

    headers_comp = ["CRITERIO", "COM. BIENES", "SOC. CIVIL", "SOC. LIMITADA\n(SL)", "SOC. LIMITADA\nPROFESIONAL (SLP)"]
    rows_comp = [
        ("Responsabilidad socios", "Ilimitada\n(personal)", "Ilimitada\n(personal)", "Limitada\nal capital", "Solidaria socio\nque actuó + SLP"),
        ("Capital mínimo", "Sin mínimo", "Sin mínimo", "3.000 €\n(o desde 1 €)", "3.000 €"),
        ("Personalidad jurídica", "No propia", "Sí (con inscripción RM)", "Sí, plena", "Sí, plena"),
        ("Constitución", "Acuerdo\nescrito/verbal", "Escritura pública\n(recomendable)", "Escritura notarial\n+ RM", "Escritura notarial\n+ RM + Colegio"),
        ("Nº mínimo socios", "2", "2", "1", "1"),
        ("Tributación renta", "IRPF socios\n(hasta 47%)", "IRPF socios\n(hasta 47%)", "IS 15%/25%", "IS 15%/25%"),
        ("Requisito colegiación", "No", "No", "No", "Sí (socios\nprofesionales)"),
        ("Doble inscripción", "No", "No", "No", "Sí: RM + Colegio"),
        ("Seguro RC obligatorio", "No", "No", "No", "Sí (art. 11 LSP)"),
        ("Idoneidad para 4 socios", "Baja", "Media", "Alta", "Media-alta\n(futura)"),
        ("Recomendación", "✗ Rechazada", "✗ Rechazada", "✔ ELEGIDA", "Futura\ntransformación"),
    ]

    t2 = doc.add_table(rows=len(rows_comp)+1, cols=5)
    t2.alignment = WD_TABLE_ALIGNMENT.CENTER
    t2.style = 'Table Grid'

    # Header
    row0 = t2.rows[0]
    for i, h in enumerate(headers_comp):
        cell = row0.cells[i]
        cell.text = ''
        run = cell.paragraphs[0].add_run(h)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        run.font.size = Pt(9)
        run.font.name = 'Calibri'
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_background(cell, '1A5C96')

    for i, row_data in enumerate(rows_comp, 1):
        row = t2.rows[i]
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            cell.text = ''
            run = cell.paragraphs[0].add_run(val)
            run.font.size = Pt(9)
            run.font.name = 'Calibri'
            if j == 0:
                run.font.bold = True
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER if j > 0 else WD_ALIGN_PARAGRAPH.LEFT
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if i % 2 == 0:
                set_cell_background(cell, 'EAF2FF')
            # Highlight SL column
            if j == 3 and i < len(rows_comp):
                set_cell_background(cell, 'D5F0E8')
            if i == len(rows_comp):
                set_cell_background(cell, 'FFFACD')
                run.font.bold = True

    set_cell_borders(t2)
    doc.add_paragraph()

    add_section_heading(doc, "3.3", "Justificación de la elección: Sociedad de Responsabilidad Limitada (SL)", level=2)

    add_body(doc, "La Sociedad de Responsabilidad Limitada (SL) es la forma jurídica idónea para Cuatro Ases Ingeniería, S.L. por las siguientes razones jurídico-económicas fundamentadas en la normativa vigente:")

    add_bullet(doc, "Limitación de responsabilidad (art. 1 TRLSC): Los socios responden únicamente hasta el límite de su aportación al capital social (3.000 € por socio), protegiendo su patrimonio personal. Esta característica es esencial para una empresa de consultoría que asume riesgos técnicos y contractuales.")
    add_bullet(doc, "Tributación ventajosa (Ley 27/2014 IS): Como sociedad de nueva creación, tributará al tipo reducido del 15% sobre la base imponible positiva durante los dos primeros períodos impositivos con resultado positivo, frente al tipo general del 25% y al IRPF de hasta el 47% que soportarían los socios en CB o SC. Adicionalmente, la Ley 28/2022 (Ley de Startups) ofrece incentivos adicionales si se califica como empresa emergente.")
    add_bullet(doc, "Constitución telemática y simplificada (Ley 18/2022 «Crea y Crece»): La sociedad puede constituirse mediante el sistema CIRCE/PAE en 10 días hábiles mediante Documento Único Electrónico (DUE), sin necesidad de presencia física en notaría para los trámites registrales.")
    add_bullet(doc, "Capital social adecuado: Se fija en 12.000 €, muy superior al mínimo legal de 3.000 €, lo que proyecta solvencia patrimonial frente a clientes y licitaciones públicas, sin comprometer excesivamente la liquidez inicial de los socios.")
    add_bullet(doc, "Posibilidad de transformación futura (art. 4 Ley 3/2009 LME): Si en el futuro los socios deciden ejercer actividades profesionales colegiadas reservadas, la SL puede transformarse en Sociedad Limitada Profesional (SLP) sin pérdida de personalidad jurídica.")
    add_bullet(doc, "La Sociedad Limitada Profesional (SLP) se descarta en la fase inicial por no ser indispensable para la consultoría de ingeniería no colegiada y por los requisitos adicionales que impone la Ley 2/2007 (doble inscripción, seguro obligatorio, régimen de responsabilidad solidaria).")

    # ════════════════════════════════════════════════════════════════════════
    # SECCIÓN 4: SOCIOS, APORTACIONES Y PARTICIPACIONES
    # ════════════════════════════════════════════════════════════════════════
    add_page_break(doc)
    add_section_heading(doc, "4", "SOCIOS, APORTACIONES Y DISTRIBUCIÓN DE PARTICIPACIONES", level=1)

    add_body(doc, "Conforme al art. 78 TRLSC, las participaciones sociales son partes alícuotas, indivisibles y acumulables del capital social, cuya titularidad confiere a los socios los derechos reconocidos en la Ley y los estatutos. El capital social de Cuatro Ases Ingeniería, S.L. queda fijado en 12.000,00 euros, íntegramente suscrito y desembolsado en el acto de constitución mediante aportaciones dinerarias.")

    add_section_heading(doc, "4.1", "Estructura de capital y participaciones", level=2)

    socios_data = [
        ("Emilio Gordillo García", "Español", "750", "4,00 €", "3.000,00 €", "25,00%"),
        ("Alberto Águila Prieto", "Español", "750", "4,00 €", "3.000,00 €", "25,00%"),
        ("Liberto Farfante López", "Español", "750", "4,00 €", "3.000,00 €", "25,00%"),
        ("Juan Mantero Clavero", "Español", "750", "4,00 €", "3.000,00 €", "25,00%"),
        ("TOTALES", "—", "3.000", "—", "12.000,00 €", "100,00%"),
    ]

    t3 = doc.add_table(rows=len(socios_data)+1, cols=6)
    t3.alignment = WD_TABLE_ALIGNMENT.CENTER
    t3.style = 'Table Grid'

    create_table_header(t3, ["SOCIO FUNDADOR", "NACION.", "Nº PARTIC.", "V. NOMINAL", "APORTACIÓN", "% CAPITAL"])

    for i, row_data in enumerate(socios_data, 1):
        is_total = i == len(socios_data)
        row = t3.rows[i]
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            cell.text = ''
            run = cell.paragraphs[0].add_run(val)
            run.font.size = Pt(10)
            run.font.name = 'Calibri'
            run.font.bold = is_total
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER if j > 0 else WD_ALIGN_PARAGRAPH.LEFT
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if is_total:
                set_cell_background(cell, '1A5C96')
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            elif i % 2 == 0:
                set_cell_background(cell, 'EAF2FF')

    set_cell_borders(t3)
    doc.add_paragraph()

    add_section_heading(doc, "4.2", "Derechos y obligaciones de los socios (arts. 93-97 TRLSC)", level=2)

    add_body(doc, "Los socios de Cuatro Ases Ingeniería, S.L. ostentarán los siguientes derechos políticos y económicos:")

    add_bullet(doc, "Derecho de voto: 1 voto por participación → 750 votos por socio (25% del total). Las mayorías reforzadas del TRLSC se calculan sobre el capital social total.")
    add_bullet(doc, "Derecho al dividendo: Proporcional a la participación (25% del beneficio distribuible por socio), previa cobertura de la reserva legal del 10% del beneficio hasta alcanzar el 20% del capital social (art. 274 TRLSC).")
    add_bullet(doc, "Derecho de suscripción preferente: En caso de ampliación de capital, los socios podrán suscribir nuevas participaciones con preferencia durante al menos 1 mes desde la publicación en el BORME (art. 304 TRLSC).")
    add_bullet(doc, "Derecho de información: Acceso a información societaria y a la documentación contable según los arts. 196-197 TRLSC.")
    add_bullet(doc, "Derecho de separación: Ante modificaciones estatutarias sustanciales, transformación o cambio de objeto social (art. 346 TRLSC).")
    add_bullet(doc, "Obligación de aportación: Cada socio desembolsará íntegramente 3.000 € en el acto de constitución mediante ingreso bancario.")

    add_section_heading(doc, "4.3", "Valoración de participaciones", level=2)

    add_body(doc, "La Ley establece tres referencias de valor para las participaciones sociales, con distinto significado jurídico:")

    t4 = doc.add_table(rows=4, cols=3)
    t4.alignment = WD_TABLE_ALIGNMENT.CENTER
    t4.style = 'Table Grid'
    create_table_header(t4, ["TIPO DE VALOR", "DEFINICIÓN", "CUATRO ASES (constitución)"])

    valores = [
        ("Valor Nominal (VN)", "Capital Social / Nº participaciones", "12.000 € / 3.000 = 4,00 €/participación"),
        ("Valor Teórico Contable (VTC)", "Fondos Propios / Nº participaciones", "12.000 € / 3.000 = 4,00 € (inicio, solo capital)"),
        ("Valor de Emisión (VE)", "Precio de suscripción en ampliaciones", "No aplicable en constitución (VE = VN)"),
    ]
    for i, (t, d, v) in enumerate(valores, 1):
        row = t4.rows[i]
        for j, val in enumerate([t, d, v]):
            cell = row.cells[j]
            cell.text = ''
            run = cell.paragraphs[0].add_run(val)
            run.font.size = Pt(10)
            run.font.name = 'Calibri'
            if j == 0: run.font.bold = True
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if i % 2 == 0:
                set_cell_background(cell, 'EAF2FF')
    set_cell_borders(t4)
    doc.add_paragraph()

    # ════════════════════════════════════════════════════════════════════════
    # SECCIÓN 5: ÓRGANOS DE GOBIERNO
    # ════════════════════════════════════════════════════════════════════════
    add_page_break(doc)
    add_section_heading(doc, "5", "ÓRGANOS DE GOBIERNO Y RESPONSABILIDADES", level=1)

    add_body(doc, "La Sociedad de Responsabilidad Limitada se rige por dos órganos sociales obligatorios conforme al TRLSC: la Junta General de Socios y el Órgano de Administración.")

    add_section_heading(doc, "5.1", "Junta General de Socios (arts. 159-206 TRLSC)", level=2)

    add_body(doc, "La Junta General es el órgano supremo de decisión de la sociedad. Dado que Cuatro Ases Ingeniería, S.L. tiene únicamente cuatro socios, todos ellos podrán participar personalmente en las deliberaciones y votaciones, sin necesidad de representación.")

    add_body(doc, "Las competencias de la Junta General incluyen: (i) aprobación de cuentas anuales y distribución de resultados; (ii) nombramiento y separación de administradores; (iii) modificación de estatutos; (iv) ampliación o reducción de capital social; (v) aprobación de la disolución de la sociedad; (vi) transformación, fusión, escisión o cesión global de activo y pasivo.")

    add_body(doc, "La Junta ordinaria deberá celebrarse en los seis primeros meses del ejercicio social para censurar la gestión social, aprobar las cuentas del ejercicio anterior y resolver sobre la aplicación del resultado (art. 164 TRLSC). La convocatoria se realizará con al menos 15 días de antelación mediante carta certificada o correo electrónico con acuse de recibo a cada socio (art. 173 TRLSC).")

    add_section_heading(doc, "5.2", "Órgano de Administración (arts. 209-252 TRLSC)", level=2)

    add_body(doc, "Los estatutos de Cuatro Ases Ingeniería, S.L. podrán prever como estructura del órgano de administración: Administrador único, Administradores solidarios, Administradores mancomunados, o Consejo de Administración. Dada la igualdad entre los cuatro socios, se recomienda la administración mancomunada con firma conjunta de dos administradores, lo que garantiza el control cruzado sin bloquear la operativa diaria.")

    add_body(doc, "Los administradores deberán cumplir el deber de diligencia (art. 225 TRLSC) y el deber de lealtad (arts. 227-232 TRLSC), respondiendo personalmente frente a la sociedad, los socios y los acreedores por los daños causados por actos contrarios a la ley o los estatutos, o por los realizados sin la diligencia debida (art. 236 TRLSC).")

    add_section_heading(doc, "5.3", "Régimen de responsabilidad (art. 1 y arts. 236-241 bis TRLSC)", level=2)

    add_body(doc, "La responsabilidad de los socios queda estrictamente limitada al capital aportado (3.000 € por socio). Sin embargo, los administradores pueden incurrir en responsabilidad personal ilimitada en los siguientes supuestos:")

    add_bullet(doc, "Responsabilidad por deudas sociales (art. 367 TRLSC): Si la sociedad incurre en causa de disolución (pérdidas que reduzcan el patrimonio neto por debajo de la mitad del capital social — art. 363.1.e) y los administradores no convocan Junta General en el plazo de 2 meses para adoptar el acuerdo de disolución o instan el concurso, responderán solidariamente de las obligaciones sociales posteriores al acaecimiento de la causa de disolución.")
    add_bullet(doc, "Responsabilidad concursal (Texto Refundido Ley Concursal, aprobado por RDLeg 1/2020): En caso de concurso culpable por dolo o culpa grave, los administradores pueden ser inhabilitados de 2 a 15 años y condenados a indemnizar los daños causados a acreedores. Son causas de concurso culpable, entre otras: no solicitar el concurso en los 2 meses siguientes al conocimiento de la insolvencia, llevar doble contabilidad, o no haber presentado cuentas anuales en los 3 ejercicios anteriores.")
    add_bullet(doc, "Responsabilidad tributaria (Ley 58/2003 LGT): Los administradores responden subsidiariamente de las deudas tributarias de la sociedad cuando se hayan producido infracciones tributarias graves o cuando la sociedad haya cesado en su actividad sin proceder a su liquidación.")

    # ════════════════════════════════════════════════════════════════════════
    # SECCIÓN 6: TRÁMITES DE CONSTITUCIÓN
    # ════════════════════════════════════════════════════════════════════════
    add_page_break(doc)
    add_section_heading(doc, "6", "TRÁMITES DE CONSTITUCIÓN PASO A PASO", level=1)

    add_body(doc, "La constitución de Cuatro Ases Ingeniería, S.L. en Sevilla requiere la realización de los siguientes trámites en el orden indicado, conforme a la presentación del profesor MARTÍN MOLINA y las instrucciones del sistema CIRCE/PAE. El proceso completo puede realizarse de forma telemática mediante el sistema STT-CIRCE a través de un Punto de Asesoramiento e Inicio de Tramitación (PAIT), o de forma presencial ante notario y el Registro Mercantil.")

    add_section_heading(doc, "6.1", "Paso 1 — Reserva del dominio web y nombre comercial (OEPM)", level=2)

    add_body(doc, "Con carácter previo al inicio de los trámites legales, se recomienda registrar el dominio web www.cuatroasesIngenieria.es o .com ante el proveedor de DNS correspondiente (Red.es para dominios .es). Simultáneamente, deberá solicitarse el registro del nombre comercial «Cuatro Ases Ingeniería» ante la Oficina Española de Patentes y Marcas (OEPM), bajo la Clase 42 del Arreglo de Niza (servicios científicos y tecnológicos, consultoría e ingeniería), conforme a la Ley 17/2001, de 7 de diciembre, de Marcas.")

    add_body(doc, "El registro de marca tiene una duración de 10 años, renovable indefinidamente por períodos sucesivos. La tasa de solicitud ante la OEPM es de 143,79 € para una clase (tasa vigente 2024). El registro confiere el derecho exclusivo de uso en todo el territorio nacional y proporciona protección frente a actos de competencia desleal por confusión (art. 6 Ley 3/1991 LCD).")

    add_section_heading(doc, "6.2", "Paso 2 — Certificación negativa de denominación social (RMC)", level=2)

    add_body(doc, "El primer trámite estrictamente mercantil es la obtención de la Certificación Negativa de Denominación Social ante el Registro Mercantil Central (RMC, Madrid). Este documento acredita que la denominación «Cuatro Ases Ingeniería» no coincide ni puede inducir a confusión con ninguna otra sociedad inscrita.")

    add_bullet(doc, "Solicitud: Formulario MOD-RMC200 o telemática a través de rmc.es. Se pueden proponer hasta 5 denominaciones alternativas por solicitud.")
    add_bullet(doc, "Plazo de emisión: 2-5 días hábiles (Reg. RM, arts. 407-413 RRM).")
    add_bullet(doc, "Validez del certificado: 3 meses para su presentación ante notario, prorrogables 3 meses más.")
    add_bullet(doc, "Coste: 16,36 € (tasa 2024).")
    add_bullet(doc, "El certificado debe ser remitido directamente por el RMC al notario designado.")

    add_section_heading(doc, "6.3", "Paso 3 — Apertura de cuenta bancaria y desembolso del capital", level=2)

    add_body(doc, "Una vez obtenida la certificación del RMC, cada socio procederá a ingresar su aportación dineraria (3.000 €) en una cuenta bancaria abierta a nombre de la sociedad en constitución en cualquier entidad financiera operante en España. El banco emitirá el correspondiente certificado de depósito del capital social, documento imprescindible para la firma de la escritura notarial.")

    add_body(doc, "Desde la fecha de apertura de la cuenta hasta la inscripción registral, los fondos quedan indisponibles salvo para gastos de constitución. El certificado bancario debe recoger explícitamente que los fondos se depositan en concepto de capital social de la sociedad en constitución con la denominación reservada.")

    add_section_heading(doc, "6.4", "Paso 4 — Escritura pública de constitución ante notario (arts. 19-23 TRLSC)", level=2)

    add_body(doc, "La escritura de constitución deberá otorgarse ante Notario y contendrá como mínimo (art. 22 TRLSC): (i) identidad de los socios fundadores; (ii) voluntad de constituir la sociedad; (iii) aportaciones de cada socio y numeración de participaciones atribuidas; (iv) estatutos sociales; y (v) identidad del administrador o administradores.")

    add_body(doc, "Los Estatutos Sociales de Cuatro Ases Ingeniería, S.L. deberán incluir obligatoriamente (art. 23 TRLSC): denominación, objeto social, domicilio, capital social (importe, participaciones y valor nominal), forma de organización de la administración, y modo de deliberar y adoptar acuerdos. El notario verificará que los estatutos no contradicen la ley.")

    add_body(doc, "La escritura pública tiene un coste notarial estimado de 150-400 € según arancel vigente (RD 1426/1989 y ulteriores). Junto a la escritura, deben aportarse: certificado RMC, certificado bancario del capital, DNI/NIE de todos los socios, y certificado de titularidad real si algún socio es persona jurídica.")

    add_section_heading(doc, "6.5", "Paso 5 — Liquidación del ITPAJD — Modalidad Operaciones Societarias (Modelo 600)", level=2)

    add_body(doc, "Las operaciones de constitución de sociedades están exentas del Impuesto sobre Transmisiones Patrimoniales y Actos Jurídicos Documentados en su modalidad de Operaciones Societarias (OS), por aplicación del art. 45.I.B.11 del Texto Refundido de la Ley del ITPAJD (RDLeg 1/1993). No obstante, la presentación del Modelo 600 es obligatoria ante la Oficina Liquidadora de la Consejería de Hacienda de la Junta de Andalucía, con resultado a ingresar de 0 euros.")

    add_body(doc, "Plazo de presentación: 30 días hábiles desde el otorgamiento de la escritura pública.")

    add_section_heading(doc, "6.6", "Paso 6 — Inscripción en el Registro Mercantil de Sevilla (arts. 19 TRLSC y 55-66 RRM)", level=2)

    add_body(doc, "Presentada la escritura de constitución (junto al Modelo 600 liquidado) ante el Registro Mercantil Provincial de Sevilla, el registrador tiene un plazo de 15 días hábiles para calificar e inscribir la sociedad. La inscripción es constitutiva para la SL: hasta ese momento, la sociedad existe solo como «sociedad en formación» con el régimen limitado del art. 37 TRLSC.")

    add_body(doc, "Con la inscripción registral, la sociedad adquiere plena personalidad jurídica. El Registro Mercantil publicará la inscripción en el Boletín Oficial del Registro Mercantil (BORME), hecho que tiene efectos erga omnes. Coste: 60-200 € aproximadamente (aranceles registrales).")

    add_section_heading(doc, "6.7", "Paso 7 — Obtención del CIF definitivo (Modelo 036 — AEAT)", level=2)

    add_body(doc, "En el acto de firma de la escritura, el notario asignará un CIF provisional que permite la operativa bancaria básica durante el período de inscripción registral. Una vez inscrita la sociedad en el Registro Mercantil, se solicitará el CIF definitivo ante la Agencia Estatal de Administración Tributaria (AEAT) mediante Modelo 036, aportando la escritura de constitución con sello registral.")

    add_body(doc, "Nota: La Orden HAC/1526/2024 eliminó el Modelo 037 (declaración censal simplificada) con efectos desde el 1 de febrero de 2025. A partir de esa fecha, todas las sociedades deben utilizar exclusivamente el Modelo 036 para alta, modificación y baja en el censo de obligados tributarios. El Modelo 036 también instrumenta el alta en el IAE.")

    add_section_heading(doc, "6.8", "Paso 8 — Alta en el IAE (integrada en Modelo 036 — AEAT)", level=2)

    add_body(doc, "El Impuesto sobre Actividades Económicas (IAE) es un tributo municipal que grava el ejercicio de actividades económicas en territorio nacional. Sin embargo, conforme al art. 82.1.c) del Texto Refundido de la Ley Reguladora de las Haciendas Locales (RDLeg 2/2004), están exentas las personas jurídicas cuya cifra de negocios sea inferior a 1.000.000 €.")

    add_body(doc, "Cuatro Ases Ingeniería, S.L. estará EXENTA del IAE durante los primeros ejercicios de actividad, ya que su cifra de negocios inicial previsiblemente no superará el umbral de 1.000.000 €. En consecuencia, no deberá presentar el Modelo 840 (alta en IAE), pero sí incluirá la actividad en el Modelo 036 a efectos censales. El Epígrafe IAE aplicable es el 741 (Ingeniería y consultoría técnica) de la Sección Segunda.")

    add_section_heading(doc, "6.9", "Paso 9 — Legalización de libros sociales y contables (Registro Mercantil)", level=2)

    add_body(doc, "Antes del inicio de las operaciones y, en todo caso, dentro de los 4 meses siguientes al cierre del ejercicio social, deberán legalizarse ante el Registro Mercantil Provincial de Sevilla los siguientes libros mercantiles (art. 18 CCom y arts. 27-33 CCom):")

    add_bullet(doc, "Libro de Actas de la Junta General y del órgano de administración.")
    add_bullet(doc, "Libro Registro de Socios: identifica a los titulares de las participaciones sociales y sus transmisiones.")
    add_bullet(doc, "Libro Diario: registro cronológico de todas las operaciones contables.")
    add_bullet(doc, "Libro de Inventarios y Cuentas Anuales: incluye balance inicial, inventarios trimestrales y cuentas anuales.")
    add_body(doc, "La legalización se realizará telemáticamente a través del portal del Registro Mercantil, presentando los libros en formato electrónico con firma digital.")

    add_section_heading(doc, "6.10", "Paso 10 — Seguridad Social: RETA y Código de Cuenta de Cotización (TGSS)", level=2)

    add_body(doc, "Los cuatro socios de Cuatro Ases Ingeniería, S.L. están obligados a darse de alta en el Régimen Especial de Trabajadores Autónomos (RETA) ante la Tesorería General de la Seguridad Social (TGSS), dado que cada uno posee el 25% del capital social y ejerce funciones de administración o trabajo efectivo en la sociedad (art. 305 LGSS, según redacción vigente).")

    add_body(doc, "La cuota mensual mínima del RETA en 2024 es de 230 € (base mínima 950,98 €; tipo del 31,20% incluyendo el Mecanismo de Equidad Intergeneracional — MEI de 0,70%). La base de cotización óptima debe determinarse en función de los ingresos esperados según el nuevo sistema de cotización por ingresos reales (RDL 13/2022).")

    add_body(doc, "Adicionalmente, si la sociedad contrata trabajadores asalariados, deberá inscribirse como empresa en la Seguridad Social, obteniendo un Código de Cuenta de Cotización (CCC) de empresa ante la TGSS, y deberá elegir la Mutua Colaboradora con la Seguridad Social para la cobertura de accidentes de trabajo y enfermedades profesionales.")

    add_section_heading(doc, "6.11", "Paso 11 — Alta de contratos de trabajo (SEPE) y apertura del centro de trabajo", level=2)

    add_body(doc, "Si la sociedad contrata trabajadores asalariados desde el inicio, deberá comunicar el alta de los contratos de trabajo al Servicio Público de Empleo Estatal (SEPE) en el plazo de 10 días siguientes a la fecha de inicio de la relación laboral. Asimismo, deberá comunicar la apertura del centro de trabajo ante la Consejería de Empleo, Empresa y Trabajo Autónomo de la Junta de Andalucía, conforme al art. 6 RD 1109/2007 y normativa autonómica aplicable.")

    add_body(doc, "En materia de Prevención de Riesgos Laborales (Ley 31/1995 LPRL), la sociedad deberá adoptar las medidas preventivas necesarias para el puesto de trabajo de oficina, siendo los riesgos principales de naturaleza ergonómica (uso continuado de pantallas de visualización de datos — PVD) y psicosocial (carga mental, fatiga laboral). El Libro de Visitas de la Inspección Provincial de Trabajo deberá estar disponible en el centro de trabajo.")

    add_section_heading(doc, "6.12", "Paso 12 — Registro de signos distintivos en la OEPM", level=2)

    add_body(doc, "Para proteger la identidad comercial de Cuatro Ases Ingeniería, S.L. en el mercado, se recomienda el registro combinado de los siguientes signos distintivos ante la Oficina Española de Patentes y Marcas (OEPM), conforme a la Ley 17/2001, de 7 de diciembre, de Marcas (LM):")

    add_bullet(doc, "Marca denominativa «Cuatro Ases Ingeniería»: Clase 42 del Nomenclátor Internacional (servicios de ingeniería, consultoría técnica y científica). Tasa: 143,79 € + 75,08 € por cada clase adicional.")
    add_bullet(doc, "Nombre comercial «Cuatro Ases Ingeniería»: Identifica a la empresa en el tráfico mercantil con independencia del nombre social.")
    add_bullet(doc, "Dominio web .es: Registrado ante Red.es. Coste anual: ~10-15 €.")
    add_body(doc, "El registro de marca otorga protección exclusiva durante 10 años, renovable indefinidamente, en todo el territorio nacional. Para expansión europea, puede solicitarse marca comunitaria ante la EUIPO (tasa básica: 850 €).")

    # ════════════════════════════════════════════════════════════════════════
    # SECCIÓN 7: OBLIGACIONES FISCALES Y CONTABLES
    # ════════════════════════════════════════════════════════════════════════
    add_page_break(doc)
    add_section_heading(doc, "7", "OBLIGACIONES FISCALES Y CONTABLES RECURRENTES", level=1)

    add_body(doc, "Una vez constituida e iniciada la actividad, Cuatro Ases Ingeniería, S.L. deberá atender las siguientes obligaciones tributarias, contables y de compliance de forma periódica.")

    add_section_heading(doc, "7.1", "Impuesto sobre Sociedades — IS (Ley 27/2014)", level=2)

    add_body(doc, "El IS grava la renta obtenida por las personas jurídicas residentes en territorio español. Cuatro Ases Ingeniería, S.L., como sociedad de nueva creación, aplicará el tipo reducido del 15% durante los dos primeros períodos impositivos con base imponible positiva (art. 29.1 LIS, según modificación introducida por la Ley 28/2022 de Startups). A partir del tercer ejercicio con beneficios, tributará al tipo general del 25%.")

    t_is = doc.add_table(rows=5, cols=3)
    t_is.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_is.style = 'Table Grid'
    create_table_header(t_is, ["MODELO", "CONCEPTO", "PLAZO"])

    is_data = [
        ("Modelo 202", "Pago fraccionado IS (3 pagos/año)", "Abril, octubre, diciembre"),
        ("Modelo 200", "Declaración anual IS", "Julio del año siguiente (25 días tras 6 meses)"),
        ("Modelo 036", "Alta/modificación censo (CIF, actividad)", "Antes del inicio o en 1 mes desde cambio"),
        ("Modelo 720", "Bienes/derechos en el extranjero (si aplica)", "Enero–marzo del ejercicio siguiente"),
    ]
    for i, (m, c, p) in enumerate(is_data, 1):
        row = t_is.rows[i]
        for j, val in enumerate([m, c, p]):
            cell = row.cells[j]
            cell.text = ''
            run = cell.paragraphs[0].add_run(val)
            run.font.size = Pt(10)
            run.font.name = 'Calibri'
            if j == 0: run.font.bold = True
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if i % 2 == 0:
                set_cell_background(cell, 'EAF2FF')
    set_cell_borders(t_is)
    doc.add_paragraph()

    add_section_heading(doc, "7.2", "Impuesto sobre el Valor Añadido — IVA (Ley 37/1992)", level=2)

    add_body(doc, "Los servicios de consultoría de ingeniería prestados a empresas (B2B) tributarán en el IVA español al tipo general del 21% (art. 90 LIVA). Las exportaciones de servicios a clientes establecidos fuera de la UE estarán exentas de IVA (art. 69 LIVA — regla de localización). Las prestaciones intracomunitarias de servicios a empresas (B2B) seguirán la regla del país del destinatario.")

    t_iva = doc.add_table(rows=4, cols=3)
    t_iva.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_iva.style = 'Table Grid'
    create_table_header(t_iva, ["MODELO", "CONCEPTO", "PLAZO"])

    iva_data = [
        ("Modelo 303", "Autoliquidación trimestral IVA", "20 abril / 20 julio / 20 octubre / 30 enero"),
        ("Modelo 390", "Resumen anual IVA", "30 enero del año siguiente"),
        ("Modelo 349", "Operaciones intracomunitarias (si aplica)", "Mensual o trimestral según volumen"),
    ]
    for i, (m, c, p) in enumerate(iva_data, 1):
        row = t_iva.rows[i]
        for j, val in enumerate([m, c, p]):
            cell = row.cells[j]
            cell.text = ''
            run = cell.paragraphs[0].add_run(val)
            run.font.size = Pt(10)
            run.font.name = 'Calibri'
            if j == 0: run.font.bold = True
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if i % 2 == 0:
                set_cell_background(cell, 'EAF2FF')
    set_cell_borders(t_iva)
    doc.add_paragraph()

    add_body(doc, "Obligaciones adicionales en materia de facturación: Los plazos de pago a empresas no superarán 60 días en el sector privado y 30 días en el sector público, conforme a la Ley 3/2004, de 29 de diciembre, por la que se establecen medidas de lucha contra la morosidad en las operaciones comerciales. La mora mercantil es automática desde el vencimiento pactado, sin necesidad de interpelación, devengándose intereses al tipo del BCE + 8 puntos porcentuales (2025).")

    add_section_heading(doc, "7.3", "Régimen Especial de Trabajadores Autónomos — RETA (arts. 305-318 LGSS)", level=2)

    add_body(doc, "Los cuatro socios de Cuatro Ases Ingeniería, S.L. están obligados al alta en el RETA por concurrir los requisitos del art. 305 LGSS: titularidad de más del 25% del capital social y realización de trabajo efectivo para la sociedad. Las cuotas mensuales se calcularán sobre la base de cotización elegida por cada autónomo según sus rendimientos netos anuales previstos, conforme al sistema de cotización por ingresos reales vigente desde enero de 2023 (RDL 13/2022).")

    t_reta = doc.add_table(rows=4, cols=3)
    t_reta.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_reta.style = 'Table Grid'
    create_table_header(t_reta, ["CONCEPTO", "BASE / TIPO 2024", "CUOTA MENSUAL ESTIMADA"])

    reta_data = [
        ("Base mínima cotización (tramo bajo)", "950,98 €/mes", "~296,70 € (31,20%)"),
        ("Base cotización recomendada (Grupo 1 Ingenieros)", "1.847,40 € (base mín. Gr. 1)", "~576,38 €/mes"),
        ("MEI (Mecanismo Equidad Intergeneracional)", "+0,70% sobre base", "Incluido en tipo 31,20%"),
    ]
    for i, (c, b, q) in enumerate(reta_data, 1):
        row = t_reta.rows[i]
        for j, val in enumerate([c, b, q]):
            cell = row.cells[j]
            cell.text = ''
            run = cell.paragraphs[0].add_run(val)
            run.font.size = Pt(10)
            run.font.name = 'Calibri'
            if j == 0: run.font.bold = True
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if i % 2 == 0:
                set_cell_background(cell, 'EAF2FF')
    set_cell_borders(t_reta)
    doc.add_paragraph()

    add_section_heading(doc, "7.4", "Libros y contabilidad mercantil (CCom y PGC)", level=2)

    add_body(doc, "Cuatro Ases Ingeniería, S.L. está obligada a llevar contabilidad ordenada conforme al Plan General de Contabilidad (PGC, aprobado por RD 1514/2007) y al Código de Comercio (arts. 25-49 CCom). Dado que en el inicio de la actividad la sociedad previsiblemente cumplirá los requisitos del modelo abreviado (art. 257 TRLSC: activo total ≤ 2.850.000 €; cifra de negocios neta ≤ 5.700.000 €; trabajadores ≤ 50), podrá formular cuentas anuales abreviadas.")

    add_body(doc, "Las cuentas anuales comprenden cinco documentos (art. 254 TRLSC): (1) Balance; (2) Cuenta de Pérdidas y Ganancias; (3) Estado de Cambios en el Patrimonio Neto (ECPN); (4) Estado de Flujos de Efectivo (EFE, solo si no puede formular modelo abreviado); y (5) Memoria. Deberán depositarse en el Registro Mercantil de Sevilla dentro del mes siguiente a su aprobación por la Junta General (dentro de los 6 meses siguientes al cierre del ejercicio → plazo máximo de depósito: 31 de julio de cada año).")

    add_body(doc, "Los libros contables deben legalizarse en el Registro Mercantil dentro de los 4 meses siguientes al cierre del ejercicio (plazo máximo: 30 de abril de cada año), mediante presentación telemática con firma digital.")

    add_section_heading(doc, "7.5", "Protección de datos personales — RGPD y LOPDGDD", level=2)

    add_body(doc, "En el ejercicio de su actividad, Cuatro Ases Ingeniería, S.L. tratará datos personales de clientes, proveedores, empleados y contactos comerciales. Este tratamiento estará sujeto al Reglamento (UE) 2016/679 (RGPD) y a la Ley Orgánica 3/2018, de 5 de diciembre, de Protección de Datos Personales y garantía de los derechos digitales (LOPDGDD).")

    add_body(doc, "Las obligaciones principales incluyen: (i) llevar un Registro de Actividades de Tratamiento (RAT); (ii) implementar medidas de seguridad técnicas y organizativas adecuadas al riesgo; (iii) informar a los interesados del tratamiento de sus datos (principio de transparencia); (iv) atender el ejercicio de los derechos ARCO+ (Acceso, Rectificación, Cancelación/Supresión, Oposición, Portabilidad, Limitación); y (v) notificar brechas de seguridad a la Agencia Española de Protección de Datos (AEPD) en un plazo máximo de 72 horas.")

    add_section_heading(doc, "7.6", "Prevención de Riesgos Laborales — PRL (Ley 31/1995 LPRL)", level=2)

    add_body(doc, "La Ley 31/1995, de 8 de noviembre, de Prevención de Riesgos Laborales (LPRL) impone a la empresa la obligación de garantizar la seguridad y salud de sus trabajadores. Para Cuatro Ases Ingeniería, S.L. —empresa de consultoría con trabajo de oficina— los riesgos principales identificados son de naturaleza ergonómica (fatiga postural, uso de pantallas de visualización de datos) y psicosocial (carga mental, estrés laboral).")

    add_body(doc, "Las medidas preventivas obligatorias incluyen: (i) evaluación inicial de riesgos por puesto de trabajo; (ii) planificación de la actividad preventiva; (iii) vigilancia de la salud (reconocimientos médicos voluntarios para el trabajador); (iv) formación e información a los trabajadores; y (v) constitución del servicio de prevención (propio, ajeno o mancomunado según tamaño). Dado que Cuatro Ases tendrá menos de 10 trabajadores inicialmente, el empresario puede asumir personalmente la prevención o concertar un servicio de prevención ajeno.")

    add_section_heading(doc, "7.7", "Compliance y prevención del blanqueo de capitales", level=2)

    add_body(doc, "Aunque Cuatro Ases Ingeniería, S.L. no estará inicialmente sujeta a las obligaciones de la Ley 10/2010, de 28 de abril, de prevención del blanqueo de capitales y de la financiación del terrorismo (por no superar el umbral de 10 trabajadores y 2 M€ de volumen de negocio), se recomienda la implementación voluntaria de un programa básico de Compliance, entendido como inversión estratégica y no como coste.")

    add_body(doc, "Un programa de Compliance efectivo para Cuatro Ases Ingeniería debe incluir: (1) Cultura de cumplimiento: liderazgo ético de los socios fundadores («tone from the top»), tolerancia cero ante conductas irregulares; (2) Mapa de riesgos: identificación y valoración de riesgos legales y éticos específicos de la actividad de consultoría (conflictos de interés, confidencialidad, facturación); (3) Controles y protocolos documentados; (4) Formación continua; (5) Canal de denuncias interno.")

    add_body(doc, "Adicionalmente, el límite legal de pagos en efectivo es de 2.500 € por operación entre empresarios (art. 7 Ley 7/2012). La empresa deberá cumplir con las autoliquidaciones telemáticas de impuestos a través de la Sede Electrónica de la AEAT.")

    # ════════════════════════════════════════════════════════════════════════
    # SECCIÓN 8: COSTES ESTIMADOS
    # ════════════════════════════════════════════════════════════════════════
    add_page_break(doc)
    add_section_heading(doc, "8", "COSTES ESTIMADOS DE CONSTITUCIÓN", level=1)

    add_body(doc, "A continuación se detallan los costes orientativos de constitución de Cuatro Ases Ingeniería, S.L. en 2026. Los importes son estimaciones basadas en aranceles oficiales y tarifas de mercado vigentes.")

    costes_data = [
        ("TRÁMITE / CONCEPTO", "BASE LEGAL / FUENTE", "IMPORTE ESTIMADO", "NOTAS"),
        ("Certificación negativa RMC", "Arts. 407-413 RRM", "16,36 €", "Tasa oficial 2024"),
        ("Apertura cuenta bancaria", "Entidad financiera", "0 – 30 €", "Variable según banco"),
        ("Escritura pública notarial", "RD 1426/1989 (arancel notarial)", "150 – 400 €", "Según complejidad y notario"),
        ("Liquidación ITPAJD Modelo 600", "Art. 45.I.B.11 TR LITPAJD", "0 € (exento)", "Presentación obligatoria"),
        ("Inscripción Registro Mercantil Sevilla", "Arancel registral", "60 – 200 €", "Según capital y objeto"),
        ("Obtención CIF definitivo Modelo 036", "AEAT", "0 €", "Trámite gratuito"),
        ("Legalización libros mercantiles (RM)", "Arts. 27-33 CCom", "10 – 60 €", "Primer ejercicio"),
        ("Registro marca OEPM (Clase 42)", "Ley 17/2001 LM", "143,79 €", "Por clase; 10 años"),
        ("Registro dominio .es (Red.es)", "Red.es", "10 – 15 €/año", "Anual renovable"),
        ("Gestoría / Asesoría integral", "Mercado Sevilla", "600 – 1.500 €", "Opcional pero recomendable"),
        ("Certificado electrónico (FNMT)", "FNMT-RCM", "0 – 14 €", "Necesario para tramitación"),
        ("Capital social desembolsado", "Art. 78 TRLSC", "12.000,00 €", "Indisponible hasta inscripción RM"),
        ("TOTAL GASTOS DE CONSTITUCIÓN\n(excluyendo capital social)", "—", "~991 – 2.374 €", "Sin gestoría: ~391 – 874 €"),
        ("INVERSIÓN TOTAL INICIAL\n(capital + gastos)", "—", "~12.991 – 14.374 €", "Estimación orientativa"),
    ]

    t5 = doc.add_table(rows=len(costes_data), cols=4)
    t5.alignment = WD_TABLE_ALIGNMENT.CENTER
    t5.style = 'Table Grid'

    for i, row_data in enumerate(costes_data):
        row = t5.rows[i]
        is_header = i == 0
        is_total = i >= len(costes_data) - 2
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            cell.text = ''
            run = cell.paragraphs[0].add_run(val)
            run.font.size = Pt(9.5)
            run.font.name = 'Calibri'
            run.font.bold = is_header or is_total or j == 0
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER if j in [2] else WD_ALIGN_PARAGRAPH.LEFT
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if is_header:
                set_cell_background(cell, '1A5C96')
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            elif is_total:
                set_cell_background(cell, 'D5E8F7')
            elif i % 2 == 0:
                set_cell_background(cell, 'EAF2FF')

    set_cell_borders(t5)
    doc.add_paragraph()

    add_body(doc, "Nota: El capital social de 12.000 € no es un gasto de constitución, sino los fondos propios que quedan a disposición de la sociedad para su operativa. Los gastos de constitución propiamente dichos (notaría, RM, tasas) son deducibles en el IS como gastos del ejercicio en que se devenguen.")

    # ════════════════════════════════════════════════════════════════════════
    # SECCIÓN 9: CRONOGRAMA
    # ════════════════════════════════════════════════════════════════════════
    add_page_break(doc)
    add_section_heading(doc, "9", "CRONOGRAMA DE CONSTITUCIÓN", level=1)

    add_body(doc, "El proceso de constitución de Cuatro Ases Ingeniería, S.L. puede completarse en un plazo de 6 a 10 semanas desde el inicio de los trámites, siguiendo la secuencia indicada. Las fases pueden solaparse parcialmente cuando los trámites son independientes entre sí.")

    crono_data = [
        ("FASE", "TRÁMITE", "ORGANISMO", "PLAZO", "SEMANA"),
        ("1", "Reserva dominio web + nombre comercial OEPM", "OEPM + Red.es", "1-3 días", "Sem. 1"),
        ("2", "Solicitud certificación negativa RMC", "RMC (Madrid)", "2-5 días hábiles", "Sem. 1-2"),
        ("3", "Apertura cuenta bancaria + depósito capital", "Entidad bancaria", "1-2 días", "Sem. 2"),
        ("4", "Otorgamiento escritura pública de constitución", "Notaría (Sevilla)", "1 día (cita previa)", "Sem. 2-3"),
        ("5", "Liquidación ITPAJD Modelo 600 (exenta)", "Junta de Andalucía (Consejería Hacienda)", "30 días hábiles", "Sem. 3"),
        ("6", "Inscripción en el Registro Mercantil de Sevilla", "RM Sevilla", "15 días hábiles", "Sem. 3-5"),
        ("7", "Obtención CIF definitivo — Modelo 036 (AEAT)", "AEAT Sevilla / Sede Electrónica", "Inmediata (telemática)", "Sem. 5"),
        ("8", "Legalización libros mercantiles y sociales", "RM Sevilla (telemático)", "Simultánea a inscripción", "Sem. 5"),
        ("9", "Alta RETA — 4 socios (TGSS)", "TGSS / Sede Electrónica SS", "Antes inicio actividad", "Sem. 5-6"),
        ("10", "Inscripción empresa SS y obtención CCC", "TGSS Sevilla", "Antes de primer contrato", "Sem. 6"),
        ("11", "Alta contratos trabajo (si aplica) — SEPE", "SEPE Sevilla", "10 días desde inicio", "Sem. 6"),
        ("12", "Comunicación apertura centro trabajo", "Consejería Trabajo Junta Andalucía", "Antes inicio actividad", "Sem. 6"),
        ("13", "Registro marca OEPM (Clase 42)", "OEPM (Madrid)", "12-18 meses resolución", "Sem. 1 (solicitud)"),
        ("14", "INICIO ACTIVIDAD COMERCIAL", "—", "—", "Sem. 7-10"),
    ]

    t6 = doc.add_table(rows=len(crono_data), cols=5)
    t6.alignment = WD_TABLE_ALIGNMENT.CENTER
    t6.style = 'Table Grid'

    for i, row_data in enumerate(crono_data):
        row = t6.rows[i]
        is_header = i == 0
        is_last = i == len(crono_data) - 1
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            cell.text = ''
            run = cell.paragraphs[0].add_run(val)
            run.font.size = Pt(9)
            run.font.name = 'Calibri'
            run.font.bold = is_header or is_last
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER if j in [0, 3, 4] else WD_ALIGN_PARAGRAPH.LEFT
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if is_header:
                set_cell_background(cell, '1A5C96')
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            elif is_last:
                set_cell_background(cell, 'D4AC0D')
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            elif i % 2 == 0:
                set_cell_background(cell, 'EAF2FF')

    set_cell_borders(t6)
    doc.add_paragraph()

    add_body(doc, "Nota: El registro de marca ante la OEPM tiene una duración de resolución de 12 a 18 meses desde la solicitud (si no existen oposiciones). No bloquea el inicio de actividad, pero la solicitud debe presentarse cuanto antes para asegurar la fecha de prioridad desde el inicio.")

    # ════════════════════════════════════════════════════════════════════════
    # SECCIÓN 10: CONCLUSIONES
    # ════════════════════════════════════════════════════════════════════════
    add_page_break(doc)
    add_section_heading(doc, "10", "CONCLUSIONES", level=1)

    add_body(doc, "El presente trabajo ha analizado de forma sistemática y fundamentada en la legislación mercantil, fiscal y laboral española el proceso de constitución de Cuatro Ases Ingeniería, S.L., empresa de consultoría de ingeniería con domicilio en Sevilla e integrada por cuatro socios fundadores con participación igualitaria del 25%.")

    add_body(doc, "Las conclusiones principales del análisis se sintetizan a continuación:")

    add_bullet(doc, "Forma jurídica idónea: La Sociedad de Responsabilidad Limitada (SL) es la forma jurídica óptima para Cuatro Ases Ingeniería en su fase inicial, por la combinación de responsabilidad limitada al capital aportado (art. 1 TRLSC), tributación favorable al IS (tipo 15% como nueva creación — Ley 27/2014), posibilidad de constitución telemática (Ley 18/2022 «Crea y Crece»), y flexibilidad estatutaria. La SLP se contempla como opción de transformación futura si el objeto social requiere actividades colegiadas.", 0)
    add_bullet(doc, "Capital social adecuado: El capital de 12.000 € (muy superior al mínimo legal de 3.000 €) proyecta solvencia patrimonial, relevante en la contratación pública y en la relación con clientes industriales, sin comprometer en exceso la liquidez de los socios.", 0)
    add_bullet(doc, "Proceso de constitución ordenado: Los 12 pasos identificados siguen la secuencia cronológica obligatoria establecida por la legislación mercantil y registral. El proceso puede completarse en 6-10 semanas mediante tramitación telemática a través del sistema CIRCE/PAE, utilizando el DUE (Documento Único Electrónico) ante un PAIT de Sevilla o de la red CADE de la Junta de Andalucía.", 0)
    add_bullet(doc, "Costes de constitución contenidos: Los gastos de constitución propiamente dichos (excluido el capital social) se estiman entre 391 y 2.374 €, según el grado de externalización a gestoría. El mayor desembolso real es el capital social de 12.000 €, que pasa inmediatamente a ser patrimonio de la sociedad.", 0)
    add_bullet(doc, "Carga fiscal y de RETA significativa: La obligación de alta en el RETA de los cuatro socios (por participación >25% + trabajo efectivo) supone una cuota mensual estimada de 296-576 € por socio, lo que exige planificar los ingresos de la sociedad desde el inicio para cubrir esta carga fija.", 0)
    add_bullet(doc, "Compliance como ventaja competitiva: La implementación temprana de un programa básico de compliance (Código Ético, canal de denuncias, mapa de riesgos) facilitará el acceso a licitaciones públicas y a clientes corporativos que exigen programas de cumplimiento a sus proveedores.", 0)
    add_bullet(doc, "Protección de la propiedad intelectual: El registro preventivo de la marca y el nombre comercial «Cuatro Ases Ingeniería» ante la OEPM (Clase 42) es una inversión estratégica que debe acometerse desde el inicio, con independencia del tiempo de resolución.", 0)

    add_body(doc, "En definitiva, la constitución de Cuatro Ases Ingeniería, S.L. es un proceso jurídicamente estructurado, económicamente viable y estratégicamente sólido que los cuatro socios fundadores pueden completar en menos de tres meses siguiendo la hoja de ruta descrita en este trabajo. La decisión de operar bajo la forma de SL desde el inicio les permite comenzar la actividad con las máximas garantías jurídicas y la menor carga administrativa, dejando abiertas las puertas para una evolución futura hacia la SLP o hacia estructuras societarias más complejas.")

    # ════════════════════════════════════════════════════════════════════════
    # SECCIÓN 11: BIBLIOGRAFÍA
    # ════════════════════════════════════════════════════════════════════════
    add_page_break(doc)
    add_section_heading(doc, "11", "BIBLIOGRAFÍA Y FUENTES", level=1)

    add_section_heading(doc, "11.1", "Legislación consultada", level=2)

    leyes = [
        "Real Decreto Legislativo 1/2010, de 2 de julio, por el que se aprueba el Texto Refundido de la Ley de Sociedades de Capital (TRLSC). BOE núm. 161, 3 de julio de 2010.",
        "Real Decreto de 22 de agosto de 1885 por el que se publica el Código de Comercio (CCom). Gaceta de Madrid núm. 289, 16 de octubre de 1885.",
        "Real Decreto 1784/1996, de 19 de julio, por el que se aprueba el Reglamento del Registro Mercantil (RRM). BOE núm. 184, 31 de julio de 1996.",
        "Ley 18/2022, de 28 de septiembre, de creación y crecimiento de empresas («Ley Crea y Crece»). BOE núm. 234, 29 de septiembre de 2022.",
        "Ley 2/2007, de 15 de marzo, de Sociedades Profesionales (LSP). BOE núm. 65, 16 de marzo de 2007. Modificada por LO 1/2025.",
        "Ley 3/2009, de 3 de abril, sobre modificaciones estructurales de las sociedades mercantiles (LME). BOE núm. 82, 4 de abril de 2009.",
        "Ley 27/2014, de 27 de noviembre, del Impuesto sobre Sociedades (LIS). BOE núm. 288, 28 de noviembre de 2014.",
        "Ley 37/1992, de 28 de diciembre, del Impuesto sobre el Valor Añadido (LIVA). BOE núm. 312, 29 de diciembre de 1992.",
        "Real Decreto Legislativo 8/2015, de 30 de octubre, por el que se aprueba el Texto Refundido de la Ley General de la Seguridad Social (LGSS). BOE núm. 261, 31 de octubre de 2015.",
        "Real Decreto Ley 13/2022, de 26 de julio, por el que se establece un nuevo sistema de cotización para los trabajadores por cuenta propia o autónomos. BOE núm. 178, 27 de julio de 2022.",
        "Ley 28/2022, de 21 de diciembre, de fomento del ecosistema de las empresas emergentes («Ley de Startups»). BOE núm. 306, 22 de diciembre de 2022.",
        "Ley 17/2001, de 7 de diciembre, de Marcas (LM). BOE núm. 294, 8 de diciembre de 2001.",
        "Ley 3/1991, de 10 de enero, de Competencia Desleal (LCD). BOE núm. 10, 11 de enero de 1991.",
        "Ley 15/2007, de 3 de julio, de Defensa de la Competencia (LDC). BOE núm. 159, 4 de julio de 2007.",
        "Real Decreto Legislativo 1/1993, de 24 de septiembre, Texto Refundido Ley del ITPAJD. BOE núm. 251, 20 de octubre de 1993.",
        "Real Decreto Legislativo 1/2020, de 5 de mayo, por el que se aprueba el Texto Refundido de la Ley Concursal. BOE núm. 127, 7 de mayo de 2020.",
        "Reglamento (UE) 2016/679 del Parlamento Europeo y del Consejo, de 27 de abril de 2016 (RGPD). DOUE L 119, 4 de mayo de 2016.",
        "Ley Orgánica 3/2018, de 5 de diciembre, de Protección de Datos Personales y garantía de los derechos digitales (LOPDGDD). BOE núm. 294, 6 de diciembre de 2018.",
        "Ley 31/1995, de 8 de noviembre, de Prevención de Riesgos Laborales (LPRL). BOE núm. 269, 10 de noviembre de 1995.",
        "Ley 10/2010, de 28 de abril, de prevención del blanqueo de capitales y de la financiación del terrorismo. BOE núm. 103, 29 de abril de 2010.",
        "Real Decreto 1514/2007, de 16 de noviembre, por el que se aprueba el Plan General de Contabilidad (PGC). BOE núm. 278, 20 de noviembre de 2007.",
        "Ley 3/2004, de 29 de diciembre, de medidas de lucha contra la morosidad en las operaciones comerciales. BOE núm. 314, 30 de diciembre de 2004.",
        "Orden HAC/1526/2024, de 30 de diciembre, que modifica la Orden EHA/1274/2007 (supresión Modelo 037). BOE núm. 315, 31 de diciembre de 2024.",
        "Real Decreto Legislativo 2/2004, de 5 de marzo, Texto Refundido Ley Reguladora Haciendas Locales (TRLRHL). BOE núm. 59, 9 de marzo de 2004.",
    ]

    for ley in leyes:
        add_bullet(doc, ley, 0)

    add_section_heading(doc, "11.2", "Fuentes institucionales y portales oficiales", level=2)

    fuentes_inst = [
        "CIRCE — Centro de Información y Red de Creación de Empresas: Sistema de tramitación telemática (STT-CIRCE) y red de PAIT. [paeelectronico.circe.es]",
        "Agencia Estatal de Administración Tributaria (AEAT): Sede Electrónica, Modelos 036, 200, 202, 303, 390, 349. [sede.agenciatributaria.gob.es]",
        "Registro Mercantil Central (RMC): Certificación negativa de denominación social, formulario MOD-RMC200. [rmc.es]",
        "Junta de Andalucía — Consejería de Empleo, Empresa y Trabajo Autónomo: Red CADE (Centros Andaluces Desarrollo Empresarial); Ventanilla Única Empresarial; tel. 012. [juntadeandalucia.es]",
        "Boletín Oficial del Estado (BOE): Consulta de textos legales vigentes. [boe.es]",
        "Oficina Española de Patentes y Marcas (OEPM): Registro de marcas, nombres comerciales y signos distintivos. [oepm.es]",
        "Tesorería General de la Seguridad Social (TGSS): Sede Electrónica, RETA, Código de Cuenta de Cotización. [sede.seg-social.gob.es]",
        "Servicio Público de Empleo Estatal (SEPE): Alta contratos de trabajo, prestaciones. [sepe.es]",
        "Agencia Española de Protección de Datos (AEPD): Guías y formularios RGPD/LOPDGDD. [aepd.es]",
    ]

    for f in fuentes_inst:
        add_bullet(doc, f, 0)

    add_section_heading(doc, "11.3", "Apuntes y material docente", level=2)

    apuntes = [
        "MARTÍN MOLINA, Pedro. Derecho de la Empresa — Máster en Ingeniería. Universidad Loyola, Sevilla. Curso 2025/2026.",
        "Módulo 1: Constitución de la empresa — Formas jurídicas, trámites constitución, contratos mercantiles, ampliación/reducción capital.",
        "Módulo 2: Modificaciones estructurales y extinción — Modificaciones estructurales (Ley 3/2009 LME), disolución y liquidación, concurso de acreedores.",
        "Módulo 3: Obligaciones contables y fiscales — Nociones básicas contabilidad (PGC), cuentas anuales, IAE, IS, IVA.",
        "Módulo 4: Derecho laboral y compliance — Prevención de Riesgos Laborales (LPRL), factores de riesgo, programa de compliance, beneficios del compliance.",
        "Módulo 6: Competencia y propiedad industrial — Competencia desleal (LCD), marcas (LM), patentes.",
    ]

    for a in apuntes:
        add_bullet(doc, a, 0)

    # ════════════════════════════════════════════════════════════════════════
    # SAVE
    # ════════════════════════════════════════════════════════════════════════
    output_path = r"C:\Users\alber\OneDrive\Desktop\Asignaturas MASTER\derecho de la empresa\Cuatro_Ases_Ingenieria_SL_Constitucion.docx"
    doc.save(output_path)
    print(f"\nDocumento generado correctamente: {output_path}")
    print(f"  Secciones: 11 secciones principales + subsecciones")
    print(f"  Tablas: 10 tablas con datos juridicos y economicos")
    print(f"  Extension estimada: 22-28 paginas")
    return output_path

if __name__ == "__main__":
    generate_document()
