# Sempre exibir os detalhes
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# Abrir o documento enviado
doc = Document("D:\Donwloads\PPP 2024 SÃO ROQUE FINAL FINAL.docx")

# === Função para configurar margens ===
def set_margins(section, top, bottom, left, right):
    section.top_margin = Cm(top)
    section.bottom_margin = Cm(bottom)
    section.left_margin = Cm(left)
    section.right_margin = Cm(right)

# Aplicar margens para todas as seções
for section in doc.sections:
    set_margins(section, 3.0, 2.0, 3.0, 2.0)

# === Formatação geral de parágrafos ===
for paragraph in doc.paragraphs:
    # Fonte: Arial, tamanho 12, cor preta
    for run in paragraph.runs:
        run.font.name = "Arial"
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(0, 0, 0)
        r = run._element
        r.rPr.rFonts.set(qn('w:eastAsia'), 'Arial')
    
    # Espaçamento 1,5 e alinhamento justificado
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

# === Notas de rodapé (se houver) ===
# Infelizmente python-docx não edita notas diretamente, então será necessário formatação manual posterior.

# Salvar o documento formatado
output_path = "D:/Donwloads/PPP_2024_FORMATADO_ABNT.docx"
doc.save(output_path)

output_path