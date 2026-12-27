import json
import sys

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


def element(tag, **attrs):
    node = OxmlElement('w:' + tag)
    for name, value in attrs.items():
        node.set(qn('w:' + name), str(value))
    return node


def style_font(style, size, color='233858'):
    style.font.name = 'Microsoft YaHei'
    style.font.size = Pt(size)
    style.font.color.rgb = RGBColor.from_string(color)
    props = style.element.get_or_add_rPr()
    props.rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei')
    if not props.xpath('./w:lang'):
        props.append(element('lang', val='zh-CN', eastAsia='zh-CN'))


def write_table(document, headings, records, widths, heights, metadata=False, spacious=False):
    table = document.add_table(rows=len(records) + (0 if metadata else 1), cols=len(widths))
    table.style = 'Table Grid'
    table.autofit = False
    props = table._tbl.tblPr
    borders = element('tblBorders')
    for side in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        borders.append(element(side, val='single', sz='6', color='CEDCF0'))
    props.append(borders)
    margins = element('tblCellMar')
    for side, val in [('top', 35), ('bottom', 35), ('left', 110), ('right', 110)]:
        margins.append(element(side, w=val, type='dxa'))
    props.append(margins)
    for column, ratio in zip(table.columns, widths):
        column.width = Cm(27.5 * ratio / 100)
    rows = records if metadata else [[(heading, True) for heading in headings]] + records
    for index, values in enumerate(rows):
        row = table.rows[index]
        header = index == 0 and not metadata
        row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        row.height = Cm(.65 if header else heights)
        row_props = row._tr.get_or_add_trPr()
        if header:
            row_props.append(element('tblHeader'))
        if spacious and not header:
            row_props.append(element('cantSplit'))
        for col, (value, fixed) in enumerate(values):
            cell = row.cells[col]
            cell.width = table.columns[col].width
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            fill = '0B559F' if header else 'E5EFF9' if fixed or value.startswith(('指标', '必赢之仗', '问题')) else 'F3F8FC' if index % 2 == 0 else 'FFFFFF'
            if value == '主短板' and not header:
                fill = 'FFE4A7'
            if header and value == '2030年':
                fill = '061F58'
            cell._tc.get_or_add_tcPr().append(element('shd', fill=fill))
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.keep_with_next = header
            if spacious and not header:
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
                paragraph.paragraph_format.space_before = Pt(3)
                paragraph.paragraph_format.line_spacing = 1.12
            run = paragraph.add_run(value)
            run.bold = fixed
            if header:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run.font.color.rgb = RGBColor.from_string('FFFFFF')
    return table


def write_matrix(document, matrix, widths):
    heading = document.add_paragraph(matrix.get('heading', matrix['name']), 'Heading 1')
    heading.paragraph_format.page_break_before = True
    document.add_paragraph(matrix['hint'])
    priority = matrix['id'] == 'priority'
    if priority:
        tool_note = matrix['guidance'][0]
        para = document.add_paragraph()
        para.add_run(tool_note['title'] + '  ').bold = True
        para.add_run(tool_note['text'])
    widths = [round(width * .70) for width in widths] + [325]
    table = document.add_table(rows=len(matrix['diagram']), cols=len(widths))
    table.autofit = False
    proportions = [Cm(27.5 * width / sum(widths)) for width in widths]
    props = table._tbl.tblPr
    margins = element('tblCellMar')
    for side, value in [('top', 0), ('bottom', 0), ('left', 95), ('right', 95)]:
        margins.append(element(side, w=value, type='dxa'))
    props.append(margins)
    for col, width in zip(table.columns, proportions):
        col.width = width
    for row in table.rows:
        for cell, width in zip(row.cells, proportions):
            cell.width = width

    for index, spec in enumerate(matrix['diagram']):
        row = table.rows[index]
        row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        row.height = Pt(spec['height'])
        row._tr.get_or_add_trPr().append(element('cantSplit'))
        col = 0
        for descriptor in spec['cells']:
            span = descriptor['span']
            cell = row.cells[col]
            if span > 1:
                cell = cell.merge(row.cells[col + span - 1])
            col += span
            cell.text = descriptor['value']
            cell.vertical_alignment = (WD_CELL_VERTICAL_ALIGNMENT.BOTTOM if descriptor.get('atBottom')
                                       else WD_CELL_VERTICAL_ALIGNMENT.CENTER)
            paragraph = cell.paragraphs[0]
            paragraph.alignment = {'right': WD_ALIGN_PARAGRAPH.RIGHT, 'center': WD_ALIGN_PARAGRAPH.CENTER}.get(
                descriptor.get('align'), WD_ALIGN_PARAGRAPH.LEFT)
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            # A blank entry inherits its paragraph style when a recorder types or pastes.
            # Reserve tight spacing solely for the decorative axis spacers.
            paragraph.paragraph_format.line_spacing = Pt(1) if spec['height'] < 10 else 1.15
            if descriptor.get('key', '').startswith('entry'):
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
                paragraph.paragraph_format.space_before = Pt(5)
                paragraph.paragraph_format.space_after = Pt(5)
            if descriptor.get('marker'):
                right_arrow = descriptor['marker'] == '►'
                paragraph.paragraph_format.line_spacing = Pt(12 if right_arrow else 8)
                paragraph.runs[0].font.size = Pt(10 if right_arrow else 7)
                paragraph.runs[0].font.color.rgb = RGBColor.from_string('527AA5')
            if paragraph.runs and (descriptor.get('key', '').startswith('title') or descriptor.get('key') in ('x', 'y')):
                paragraph.runs[0].bold = True
                if descriptor.get('key', '').startswith('title'):
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

            cell_props = cell._tc.get_or_add_tcPr()
            quadrant = descriptor.get('quadrant')
            edges = {}
            if quadrant is not None:
                cell_props.append(element('shd', fill=matrix['colors'][quadrant]))
                edges['left' if quadrant % 2 == 0 else 'right'] = ('9DAFC0', 5)
                if index == 2:
                    edges['top'] = ('9DAFC0', 5)
                if index == 7:
                    edges['bottom'] = ('9DAFC0', 5)
            if descriptor.get('east'):
                edges['right'] = ('527AA5', 10)
            if descriptor.get('south'):
                edges['bottom'] = ('527AA5', 10)
            if edges:
                borders = element('tcBorders')
                for side, (color, weight) in edges.items():
                    borders.append(element(side, val='single', sz=weight, color=color))
                cell_props.insert_element_before(borders, 'w:shd')

    if priority:
        arrow = table.cell(4, 6).merge(table.cell(5, 6))
        arrow.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    spans = [(3, 7, matrix['guidance'][1])] if priority else [
        (index * 2 + 1, index * 2 + 2, item) for index, item in enumerate(matrix['guidance'])
    ]
    for start, end, card in spans:
        box = table.cell(start, 7).merge(table.cell(end, 7))
        box.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        box._tc.get_or_add_tcPr().append(element('shd', fill='F3EADA' if end == 6 else 'FAF7F1'))
        line = box.paragraphs[0]
        line.paragraph_format.left_indent = Pt(8)
        line.paragraph_format.space_after = Pt(3)
        title = line.add_run(card['title'])
        title.bold = True
        title.font.color.rgb = RGBColor.from_string('916B2B')
        body = box.add_paragraph(card['text'])
        body.paragraph_format.left_indent = Pt(8)


def make_file(job):
    document = Document()
    document.core_properties.title = job['topic']['name'] + '研讨画布填报模板'
    document.core_properties.author = '共研 AI'
    section = document.sections[0]
    section.page_width = Cm(29.7)
    section.page_height = Cm(21)
    section.top_margin = Cm(1.0)
    section.bottom_margin = Cm(1.1)
    section.left_margin = Cm(1.1)
    section.right_margin = Cm(1.1)
    normal = document.styles['Normal']
    normal.paragraph_format.space_after = Pt(4)
    normal.paragraph_format.line_spacing = 1.12
    style_font(normal, 10.5)
    for name, size in [('Title', 19), ('Heading 1', 16), ('Heading 2', 11.5)]:
        style = document.styles[name]
        style_font(style, size, '193C76')
        style.font.bold = True
        style.paragraph_format.space_before = Pt(5)
        style.paragraph_format.space_after = Pt(4)
        borders = style.element.xpath('./w:pPr/w:pBdr/w:bottom')
        for border in borders:
            border.set(qn('w:val'), 'nil')
    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    footer.add_run(job['topic']['name'] + '研讨画布')
    document.add_paragraph(job['topic']['name'] + '研讨画布填报模板', 'Title')
    labels = job['metadataLabels']
    info = [
        [(labels[0], True), (job['code'], True), (labels[1], True), (job['topic']['name'], True)],
        [(labels[2], True), ('', False), (labels[3], True), ('', False)],
    ]
    write_table(document, [], info, [14, 36, 14, 36], .53, metadata=True)
    intro = document.add_paragraph('适用小组  ' + job['groupText'] + '。画布可增行增列，请保留原表头并填写新增列名。两张矩阵填在各色块的留白处。')
    intro.paragraph_format.space_before = Pt(5)
    for i, canvas in enumerate(job['canvases']):
        heading = document.add_paragraph(job['topic']['name'] + '  ' + canvas['tab'] + '  ' + canvas['title'], 'Heading 1')
        heading.paragraph_format.page_break_before = i > 0
        if i == 0:
            document.add_paragraph(job['inlineHint']).paragraph_format.keep_with_next = True
        if canvas.get('lead'):
            document.add_paragraph(canvas['lead']).paragraph_format.keep_with_next = True
        if i == 0 and job['topic']['kind'] != 'business':
            document.add_paragraph(canvas['hint']).paragraph_format.keep_with_next = True
        for index, table in enumerate(canvas['tables']):
            if table['title']:
                document.add_paragraph(table['title'], 'Heading 2')
            elif index:
                p = document.add_paragraph()
                p.paragraph_format.space_after = Pt(1)
                p.paragraph_format.line_spacing = Pt(3)
                p.paragraph_format.keep_with_next = True
            headings = [column['label'] for column in table['columns']]
            records = [[(cell['initial'], cell['fixed']) for cell in row] for row in table['rows']]
            spacious = any(cell.get('discussion') for row in table['rows'] for cell in row)
            height = 5.22 if spacious else .95
            write_table(document, headings, records, [column['width'] for column in table['columns']], height, spacious=spacious)
        if canvas.get('questions'):
            document.add_paragraph('\n'.join(f'{j + 1}. {question}' for j, question in enumerate(canvas['questions'])))
        if i != 0 or job['topic']['kind'] == 'business':
            document.add_paragraph(canvas['hint'])
        if i == 2:
            label = job['topic']['name'] + job['topic']['result'] if job['topic']['kind'] == 'business' else job['topic']['result']
            document.add_paragraph(f"{label}  P{job['topic']['page']}").alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for matrix in job['matrices']:
        write_matrix(document, matrix, job['matrixDiagramWidths'])
    document.save(job['file'])
    reread = Document(job['file'])
    assert reread.tables[0].rows[0].cells[1].text == job['code']
    for i, matrix in enumerate(job['matrices']):
        block = reread.tables[len(reread.tables) - 2 + i]
        assert matrix['axis']['y'] in [cell.text for cell in block.rows[0].cells]
    for i, table in enumerate((table for canvas in job['canvases'] for table in canvas['tables']), 1):
        assert [cell.text for cell in reread.tables[i].rows[0].cells] == [column['label'] for column in table['columns']]


for template in json.load(sys.stdin):
    make_file(template)
