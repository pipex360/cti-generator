"""Estilos y formateo para documentos CTI."""

from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn


# Colores corporativos
COLOR_AZUL_OSCURO = RGBColor(0x1F, 0x3A, 0x5F)
COLOR_AZUL_MEDIO = RGBColor(0x2E, 0x5C, 0x8A)
COLOR_GRIS_CLARO = RGBColor(0xF2, 0xF2, 0xF2)
COLOR_BLANCO = RGBColor(0xFF, 0xFF, 0xFF)
COLOR_NEGRO = RGBColor(0x00, 0x00, 0x00)
COLOR_GRIS_TEXTO = RGBColor(0x33, 0x33, 0x33)

# Fuentes
FUENTE_PRINCIPAL = "Calibri"
FUENTE_TITULOS = "Calibri"

# Tamaños
TAMANO_TITULO = Pt(16)
TAMANO_HEADING1 = Pt(14)
TAMANO_HEADING2 = Pt(12)
TAMANO_HEADING3 = Pt(11)
TAMANO_CUERPO = Pt(11)
TAMANO_TABLA = Pt(10)
TAMANO_PIE = Pt(8)

# Márgenes
MARGEN_SUPERIOR = Cm(2.5)
MARGEN_INFERIOR = Cm(2.5)
MARGEN_IZQUIERDO = Cm(2.5)
MARGEN_DERECHO = Cm(2.5)


def configurar_margenes(section):
    """Configura los márgenes de la sección del documento."""
    section.top_margin = MARGEN_SUPERIOR
    section.bottom_margin = MARGEN_INFERIOR
    section.left_margin = MARGEN_IZQUIERDO
    section.right_margin = MARGEN_DERECHO


def formato_parrafo_cuerpo(paragraph):
    """Aplica formato estándar a un párrafo de cuerpo de texto."""
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf = paragraph.paragraph_format
    pf.space_after = Pt(6)
    pf.space_before = Pt(3)
    pf.line_spacing = 1.15
    for run in paragraph.runs:
        run.font.name = FUENTE_PRINCIPAL
        run.font.size = TAMANO_CUERPO
        run.font.color.rgb = COLOR_GRIS_TEXTO


def formato_heading1(paragraph):
    """Aplica formato a Heading 1."""
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = paragraph.paragraph_format
    pf.space_before = Pt(18)
    pf.space_after = Pt(10)
    for run in paragraph.runs:
        run.font.name = FUENTE_TITULOS
        run.font.size = TAMANO_HEADING1
        run.font.bold = True
        run.font.color.rgb = COLOR_AZUL_OSCURO


def formato_heading2(paragraph):
    """Aplica formato a Heading 2."""
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = paragraph.paragraph_format
    pf.space_before = Pt(12)
    pf.space_after = Pt(6)
    for run in paragraph.runs:
        run.font.name = FUENTE_TITULOS
        run.font.size = TAMANO_HEADING2
        run.font.bold = True
        run.font.color.rgb = COLOR_AZUL_MEDIO


def formato_heading3(paragraph):
    """Aplica formato a Heading 3."""
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = paragraph.paragraph_format
    pf.space_before = Pt(10)
    pf.space_after = Pt(4)
    for run in paragraph.runs:
        run.font.name = FUENTE_TITULOS
        run.font.size = TAMANO_HEADING3
        run.font.bold = True
        run.font.color.rgb = COLOR_AZUL_MEDIO


def formato_titulo_documento(paragraph):
    """Aplica formato al título principal del documento."""
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = paragraph.paragraph_format
    pf.space_before = Pt(24)
    pf.space_after = Pt(12)
    for run in paragraph.runs:
        run.font.name = FUENTE_TITULOS
        run.font.size = TAMANO_TITULO
        run.font.bold = True
        run.font.color.rgb = COLOR_AZUL_OSCURO


def formato_lista(paragraph):
    """Aplica formato a un item de lista."""
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf = paragraph.paragraph_format
    pf.space_after = Pt(3)
    pf.space_before = Pt(2)
    pf.line_spacing = 1.15
    pf.left_indent = Cm(1.27)
    for run in paragraph.runs:
        run.font.name = FUENTE_PRINCIPAL
        run.font.size = TAMANO_CUERPO
        run.font.color.rgb = COLOR_GRIS_TEXTO


def set_cell_shading(cell, color_hex):
    """Aplica color de fondo a una celda de tabla."""
    shading_elm = cell._element.get_or_add_tcPr()
    shading = shading_elm.makeelement(
        qn("w:shd"),
        {
            qn("w:fill"): color_hex,
            qn("w:val"): "clear",
        },
    )
    shading_elm.append(shading)


def formato_tabla(table):
    """Aplica formato estándar a una tabla."""
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl = table._element
    tbl_pr = tbl.tblPr if tbl.tblPr is not None else tbl.makeelement(qn("w:tblPr"), {})
    borders = tbl_pr.makeelement(
        qn("w:tblBorders"),
        {},
    )
    for border_name in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        border = borders.makeelement(
            qn(f"w:{border_name}"),
            {
                qn("w:val"): "single",
                qn("w:sz"): "4",
                qn("w:space"): "0",
                qn("w:color"): "BFBFBF",
            },
        )
        borders.append(border)
    tbl_pr.append(borders)


def formato_celda_header(cell):
    """Aplica formato de encabezado a una celda de tabla."""
    set_cell_shading(cell, "1F3A5F")
    for paragraph in cell.paragraphs:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in paragraph.runs:
            run.font.name = FUENTE_PRINCIPAL
            run.font.size = TAMANO_TABLA
            run.font.bold = True
            run.font.color.rgb = COLOR_BLANCO


def formato_celda_normal(cell):
    """Aplica formato estándar a una celda de tabla."""
    for paragraph in cell.paragraphs:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        for run in paragraph.runs:
            run.font.name = FUENTE_PRINCIPAL
            run.font.size = TAMANO_TABLA
            run.font.color.rgb = COLOR_GRIS_TEXTO
