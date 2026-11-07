"""Generate original, fictional starter templates. No user files are read."""
import json
import sys
from pathlib import Path
from PIL import Image, ImageDraw
from docx import Document
from docx.shared import Inches
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from pptx import Presentation
from pptx.util import Inches as SlideInches, Pt
from pptx.dml.color import RGBColor

ROOT = Path(__file__).resolve().parents[1]


def template(slug, title, kind, extension):
    root = ROOT / 'skills' / ('artifact-template-' + slug)
    (root / 'assets').mkdir(parents=True, exist_ok=True)
    (root / 'SKILL.md').write_text('---\nname: ' + title + '\ndescription: Original fictional starter template for ' + kind + '.\n---\n\n# ' + title + '\n\nRead artifact-template.json and copy the reference before editing. Replace all sample values with supplied facts. Keep the reference read-only; save a separate output. These original examples are Apache-2.0.\n', encoding='utf-8')
    (root / 'artifact-template.json').write_text(json.dumps({'schemaVersion': 1, 'kind': kind, 'reference': 'assets/reference.' + extension, 'preview': 'assets/preview.png'}, indent=2), encoding='utf-8')
    return root / 'assets'


def main():
    word = template('project-review', 'Project Review', 'document', 'docx')
    chart = Image.new('RGB', (800, 300), 'white')
    draw = ImageDraw.Draw(chart)
    for x, height, color, label in [(80, 110, '#18786b', 'Design'), (320, 165, '#b65c36', 'Build'), (560, 220, '#405f94', 'Review')]:
        draw.rectangle((x, 260 - height, x + 120, 260), fill=color)
        draw.text((x, 275), label, fill='#202528')
    chart.save(word / 'diagram.png')
    doc = Document()
    doc.core_properties.author = 'DSH Office contributors'
    doc.add_heading('Project Review', 0)
    doc.add_paragraph('Fictional sample | Replace with your project facts')
    doc.add_heading('Executive summary', 1)
    doc.add_paragraph('The pilot has completed its design milestone. Replace this paragraph with a verified project summary.')
    doc.add_picture(str(word / 'diagram.png'), width=Inches(5.5))
    table = doc.add_table(rows=1, cols=3)
    for cell, value in zip(table.rows[0].cells, ['Milestone', 'Owner', 'Status']):
        cell.text = value
    for row in [('Design', 'Team A', 'Complete'), ('Build', 'Team B', 'In progress')]:
        for cell, value in zip(table.add_row().cells, row):
            cell.text = value
    doc.save(word / 'reference.docx')

    excel = template('project-budget', 'Project Budget', 'spreadsheet', 'xlsx')
    book = Workbook()
    book.properties.creator = 'DSH Office contributors'
    sheet = book.active
    sheet.title = 'Budget'
    sheet.merge_cells('A1:D1')
    sheet['A1'] = 'PROJECT BUDGET - FICTIONAL SAMPLE'
    sheet['A1'].font = Font(bold=True, size=16, color='FFFFFF')
    sheet['A1'].fill = PatternFill('solid', fgColor='18786B')
    sheet.append(['Item', 'Quantity', 'Unit cost', 'Amount'])
    for row in [('Design', 2, 500, '=B3*C3'), ('Build', 4, 650, '=B4*C4'), ('Review', 2, 300, '=B5*C5')]:
        sheet.append(row)
    sheet.append(['Total', None, None, '=SUM(D3:D5)'])
    for column, width in [('A', 44), ('B', 16), ('C', 18), ('D', 18)]:
        sheet.column_dimensions[column].width = width
    for row in sheet.iter_rows(min_row=3, max_row=6, min_col=3, max_col=4):
        for cell in row:
            cell.number_format = '#,##0.00'
    sheet.freeze_panes = 'B3'
    book.save(excel / 'reference.xlsx')

    ppt = template('project-brief', 'Project Brief', 'presentation', 'pptx')
    deck = Presentation()
    deck.slide_width, deck.slide_height = SlideInches(12), SlideInches(6.75)
    deck.core_properties.author = 'DSH Office contributors'
    for title, subtitle in [('Project Brief', 'Fictional sample - replace with your project'), ('Milestones', 'Design / Build / Review')]:
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = RGBColor.from_string('F5F7F7')
        box = slide.shapes.add_textbox(SlideInches(.7), SlideInches(.8), SlideInches(10.5), SlideInches(1.2))
        p = box.text_frame.paragraphs[0]
        p.text = title
        p.font.size, p.font.bold = Pt(38), True
        p.font.color.rgb = RGBColor.from_string('18786B')
        text = slide.shapes.add_textbox(SlideInches(.75), SlideInches(2.1), SlideInches(10.5), SlideInches(1))
        text.text_frame.text = subtitle
        text.text_frame.paragraphs[0].font.size = Pt(22)
        for index, label in enumerate(['Scope', 'Delivery', 'Next steps']):
            shape = slide.shapes.add_shape(1, SlideInches(.75 + index * 3.7), SlideInches(4), SlideInches(3.3), SlideInches(1.4))
            shape.fill.solid()
            shape.fill.fore_color.rgb = RGBColor.from_string(['18786B', 'B65C36', '405F94'][index])
            shape.text_frame.text = label
    deck.save(ppt / 'reference.pptx')
    for directory in [word, excel, ppt]:
        # The catalog preview is a generated overview, not a native Office render.
        preview = chart.copy()
        ImageDraw.Draw(preview).text((25, 15), directory.parent.name + ' | original sample overview', fill='#202528')
        preview.save(directory / 'preview.png')
    print('Generated 3 original fictional templates; no private inputs used.')


if __name__ == '__main__':
    main()
