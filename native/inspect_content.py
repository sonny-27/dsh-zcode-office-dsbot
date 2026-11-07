"""Read-only Word/Excel content snapshots with source-level selection anchors."""
import base64
import hashlib
import json
import math
import sys
from datetime import date, datetime, time
from io import BytesIO
from pathlib import Path
from types import SimpleNamespace
from xml.etree import ElementTree
from zipfile import ZipFile

sys.dont_write_bytecode = True
from template_assets import validate


def bounded(value, minimum, maximum):
    return max(minimum, min(maximum, value))


def word_snapshot(data, options):
    from docx import Document
    from docx.oxml.ns import qn
    from docx.text.paragraph import Paragraph
    from PIL import Image
    document = Document(BytesIO(data))
    regions = [('body', '正文', document.part, document.element.body, '/w:document/w:body')]
    seen = set()
    for relation in document.part.rels.values():
        if not relation.is_external and relation.reltype.rsplit('/', 1)[-1] in ('header', 'footer'):
            part = relation.target_part
            if str(part.partname) in seen:
                continue
            seen.add(str(part.partname))
            label = '页眉' if relation.reltype.endswith('/header') else '页脚'
            regions.append((str(part.partname).lstrip('/'), label + ' ' + str(part.partname).rsplit('/', 1)[-1], part, part.element, '/w:hdr' if label == '页眉' else '/w:ftr'))
    selected = options.get('region', 'body')
    target = next((region for region in regions if region[0] == selected), None)
    if target is None:
        raise ValueError('所选文档部件不存在')
    _, _, part, container, prefix = target
    blocks = [node for node in container if node.tag in (qn('w:p'), qn('w:tbl'))]
    start = bounded(options.get('start', 1), 1, max(1, len(blocks)))
    count = options.get('count', 40)
    budget = {'image': 0, 'text': 0}
    warnings = []
    parent = SimpleNamespace(part=part)

    def anchor(kind, path, label):
        return {'id': str(part.partname).lstrip('/') + '#' + path, 'kind': kind, 'part': str(part.partname).lstrip('/'), 'path': path, 'label': label}

    def font_style(font):
        result = {}
        for name in ('bold', 'italic', 'underline'):
            value = getattr(font, name, None)
            if value is not None:
                result[name] = bool(value)
        if font.size:
            result['size'] = bounded(font.size.pt, 7, 36)
        if font.name:
            result['font'] = str(font.name)[:100]
        if font.color and font.color.type is not None and font.color.rgb is not None:
            result['color'] = '#' + str(font.color.rgb)
        return result

    def picture(node, path, index):
        result = anchor('image', node.getroottree().getpath(node), f'图片 {index}')
        properties = node.xpath('.//wp:docPr')
        if properties:
            result.update({'drawingId': properties[0].get('id'), 'name': properties[0].get('name', ''), 'alt': properties[0].get('descr', '')})
            result['label'] = result['name'] or result['label']
        extent = node.xpath('.//wp:extent')
        if extent:
            result['width'] = bounded(int(extent[0].get('cx', '0')) / 9525, 20, 900)
        blips = node.xpath('.//a:blip')
        relationship = blips[0].get(qn('r:embed')) if blips else None
        if relationship is None:
            legacy = next((item for item in node.iter() if item.tag.endswith('}imagedata')), None)
            relationship = legacy.get(qn('r:id')) if legacy is not None else None
        result['relationshipId'] = relationship
        if not relationship or relationship not in part.related_parts:
            result['previewError'] = '外部或不支持的图片引用'
            return result
        image_part = part.related_parts[relationship]
        result['imagePart'] = str(image_part.partname).lstrip('/')
        result['sha256'] = hashlib.sha256(image_part.blob).hexdigest()
        related = []
        for item in node.iter():
            candidate = item.get(qn('r:embed'))
            if candidate and candidate != relationship and candidate in part.related_parts:
                other = part.related_parts[candidate]
                related.append({'relationshipId': candidate, 'part': str(other.partname).lstrip('/'), 'sha256': hashlib.sha256(other.blob).hexdigest()})
        if related:
            result['relatedImageParts'] = related[:10]
        try:
            with Image.open(BytesIO(image_part.blob)) as image:
                if image.width * image.height > 40000000:
                    raise ValueError('图片尺寸超过预览上限')
                image.thumbnail((1280, 1280))
                output = BytesIO()
                if image.mode in ('RGBA', 'LA') or 'transparency' in image.info:
                    image.convert('RGBA').save(output, 'PNG')
                    mime = 'image/png'
                else:
                    image.convert('RGB').save(output, 'JPEG', quality=85)
                    mime = 'image/jpeg'
                encoded = base64.b64encode(output.getvalue()).decode('ascii')
                if len(encoded) > 3000000 or budget['image'] + len(encoded) > 12000000:
                    raise ValueError('图片预览总量超过上限')
                budget['image'] += len(encoded)
                result['preview'] = 'data:' + mime + ';base64,' + encoded
        except Exception as error:
            result['previewError'] = str(error)[:200]
        return result

    def paragraph(node, path, label):
        result = anchor('paragraph', path, label)
        paragraph = Paragraph(node, parent)
        try:
            result['style'] = font_style(paragraph.style.font)
            result['styleName'] = paragraph.style.name
        except Exception:
            result['style'] = {}
        alignment = paragraph.paragraph_format.alignment
        result['align'] = {0: 'left', 1: 'center', 2: 'right', 3: 'justify'}.get(alignment, 'left')
        result['runs'] = []
        drawing_index = 0

        def walk(element, style):
            nonlocal drawing_index
            if element.tag in (qn('w:del'), qn('w:moveFrom')):
                return
            if element.tag.endswith('}AlternateContent'):
                preferred = next((child for child in element if child.tag.endswith('}Choice')), next(iter(element), None))
                if preferred is not None:
                    walk(preferred, style)
                return
            if element.tag == qn('w:r'):
                from docx.text.run import Run
                style = {**style, **font_style(Run(element, paragraph).font)}
            if element.tag in (qn('w:t'), qn('w:tab'), qn('w:br'), qn('w:cr')):
                value = element.text or '' if element.tag == qn('w:t') else '\t' if element.tag == qn('w:tab') else '\n'
                remaining = min(12000 - sum(len(run.get('text', '')) for run in result['runs']), 1000000 - budget['text'])
                if remaining > 0:
                    result['runs'].append({'kind': 'text', 'text': value[:remaining], 'style': style})
                    budget['text'] += len(value[:remaining])
                if len(value) > max(0, remaining):
                    result['truncated'] = True
                return
            if element.tag in (qn('w:drawing'), qn('w:pict')):
                drawing_index += 1
                result['runs'].append(picture(element, path, drawing_index))
                return
            for child in element:
                walk(child, style)
        walk(node, result['style'])
        result['text'] = ''.join(run.get('text', '') for run in result['runs'])
        return result

    def contents(element, path, depth=0):
        result, counters = [], {'p': 0, 'tbl': 0}
        for child in element:
            tag = 'p' if child.tag == qn('w:p') else 'tbl' if child.tag == qn('w:tbl') else None
            if tag:
                counters[tag] += 1
                location = path + f'/w:{tag}[{counters[tag]}]'
                result.append(paragraph(child, location, f'段落 P{counters[tag]}') if tag == 'p' else table(child, location, depth))
        return result

    def table(node, path, depth):
        result = anchor('table', path, '表格 ' + path.rsplit('[', 1)[-1].rstrip(']'))
        result['rows'] = []
        if depth > 3:
            result['truncated'] = True
            return result
        rows = node.findall(qn('w:tr'))
        total_cells, vertical_merges = 0, {}
        for row_index, row in enumerate(rows[:100], 1):
            cells, column = [], 1
            for cell_index, cell in enumerate(row.findall(qn('w:tc')), 1):
                total_cells += 1
                if total_cells > 800:
                    result['truncated'] = True
                    break
                cell_path = path + f'/w:tr[{row_index}]/w:tc[{cell_index}]'
                value = anchor('table-cell', cell_path, f'表格单元格 R{row_index}C{column}')
                span = cell.xpath('./w:tcPr/w:gridSpan')
                value['colSpan'] = bounded(int(span[0].get(qn('w:val'), '1')) if span else 1, 1, 100)
                merge = cell.xpath('./w:tcPr/w:vMerge')
                if merge and merge[0].get(qn('w:val')) != 'restart' and column in vertical_merges:
                    vertical_merges[column]['rowSpan'] += 1
                    column += value['colSpan']
                    continue
                value['rowSpan'] = 1
                if merge:
                    vertical_merges[column] = value
                else:
                    vertical_merges.pop(column, None)
                value['children'] = contents(cell, cell_path, depth + 1)
                cells.append(value)
                column += value['colSpan']
            result['rows'].append(cells)
            if total_cells > 800:
                break
        if len(rows) > 100:
            result['truncated'] = True
        return result

    items, counters = [], {'p': 0, 'tbl': 0}
    for index, node in enumerate(blocks, 1):
        tag = 'p' if node.tag == qn('w:p') else 'tbl'
        counters[tag] += 1
        if start <= index < start + count:
            path = prefix + f'/w:{tag}[{counters[tag]}]'
            items.append(paragraph(node, path, f'段落 P{counters[tag]}') if tag == 'p' else table(node, path, 0))
    return {'kind': 'document', 'region': selected, 'regions': [{'id': value[0], 'title': value[1]} for value in regions],
            'start': start, 'count': count, 'total': len(blocks), 'items': items, 'warnings': warnings}


def excel_snapshot(data, options):
    from openpyxl import load_workbook
    from openpyxl.cell.read_only import EMPTY_CELL
    from openpyxl.styles.colors import COLOR_INDEX
    from openpyxl.utils import coordinate_to_tuple, get_column_letter, range_boundaries
    book = load_workbook(BytesIO(data), read_only=True, data_only=False, keep_links=False)
    values = load_workbook(BytesIO(data), read_only=True, data_only=True, keep_links=False)
    try:
        name = options.get('sheet') or (book.active.title if book.active.sheet_state == 'visible' else next((sheet.title for sheet in book if sheet.sheet_state == 'visible'), book.sheetnames[0]))
        if name not in book.sheetnames:
            raise ValueError('工作表不存在')
        sheet, cached = book[name], values[name]
        max_row, max_col = sheet.max_row, sheet.max_column
        namespace = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
        if not max_row or not max_col or (max_row, max_col) == (1, 1):
            # Some producers omit dimensions or write A1 for a populated sheet.
            max_row, max_col = 1, 1
            with ZipFile(BytesIO(data)) as archive:
                with archive.open(sheet._worksheet_path) as stream:
                    for _, node in ElementTree.iterparse(stream, events=('end',)):
                        if node.tag == namespace + 'c' and node.attrib.get('r'):
                            actual_row, actual_col = coordinate_to_tuple(node.attrib['r'])
                            max_row, max_col = max(max_row, actual_row), max(max_col, actual_col)
                        elif node.tag == namespace + 'mergeCell':
                            _, _, actual_col, actual_row = range_boundaries(node.attrib['ref'])
                            max_row, max_col = max(max_row, actual_row), max(max_col, actual_col)
                        node.clear()
        max_row, max_col = bounded(max_row, 1, 1048576), bounded(max_col, 1, 16384)
        row = bounded(options.get('row', 1), 1, max_row)
        col = bounded(options.get('column', 1), 1, max_col)
        count, width = options.get('rows', 80), options.get('columns', 20)
        last_row, last_col = min(max_row, row + count - 1), min(max_col, col + width - 1)
        themes = []
        if book.loaded_theme:
            theme = ElementTree.fromstring(book.loaded_theme)
            for node in theme.iter():
                if node.tag.endswith('}clrScheme'):
                    scheme = {item.tag.rsplit('}', 1)[-1]: next(iter(item)).attrib.get('lastClr', next(iter(item)).attrib.get('val', '000000')) for item in node}
                    themes = [scheme.get(name, '000000') for name in ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']]
                    break

        def color(value):
            if value is None:
                return None
            raw = value.rgb if value.type == 'rgb' else themes[value.theme] if value.type == 'theme' and value.theme < len(themes) else COLOR_INDEX[value.indexed] if value.type == 'indexed' and value.indexed < len(COLOR_INDEX) else None
            if not isinstance(raw, str) or len(raw) not in (6, 8):
                return None
            raw = raw[-6:]
            try:
                channels = [int(raw[offset:offset + 2], 16) for offset in (0, 2, 4)]
                tint = value.tint or 0
                channels = [round(channel * (1 + tint) if tint < 0 else channel * (1 - tint) + 255 * tint) for channel in channels]
                return '#' + ''.join(f'{bounded(channel, 0, 255):02x}' for channel in channels)
            except ValueError:
                return None

        def display(value):
            if value is None:
                return ''
            if isinstance(value, (datetime, date, time)):
                return value.isoformat(sep=' ') if isinstance(value, datetime) else value.isoformat()
            if isinstance(value, float) and not math.isfinite(value):
                return str(value)
            return str(value)[:4000]

        def cell_data(cell, value, r, c):
            formula = cell.value if cell.data_type == 'f' else None
            if formula is not None and not isinstance(formula, str):
                formula = getattr(formula, 'text', None) or str(formula)
            actual = value.value if formula and value.value is not None else cell.value
            font, fill, align = cell.font or book._fonts[0], cell.fill or book._fills[0], cell.alignment or book._alignments[0]
            return {'row': r, 'column': c, 'address': f'{get_column_letter(c)}{r}', 'text': display(actual), 'formula': str(formula)[:4000] if formula else None,
                    'numberFormat': cell.number_format, 'style': {'bold': bool(font.b), 'italic': bool(font.i), 'color': color(font.color),
                    'background': color(fill.fgColor) if fill.patternType == 'solid' else None, 'size': bounded(font.sz or 11, 7, 30),
                    'align': align.horizontal if align.horizontal in ('left', 'center', 'right', 'justify') else 'right' if isinstance(actual, (float, int)) else 'left', 'wrap': bool(align.wrap_text)}}

        source_rows = sheet.iter_rows(min_row=row, max_row=last_row, min_col=col, max_col=last_col)
        value_rows = cached.iter_rows(min_row=row, max_row=last_row, min_col=col, max_col=last_col)
        cells = []
        for r in range(row, last_row + 1):
            source, value = next(source_rows, ()), next(value_rows, ())
            cells.append([cell_data(source[index] if index < len(source) else EMPTY_CELL,
                                    value[index] if index < len(value) else EMPTY_CELL, r, c)
                          for index, c in enumerate(range(col, last_col + 1))])
        hidden_rows, hidden_cols, row_heights, col_widths, merges = [], [], {}, {}, []
        with ZipFile(BytesIO(data)) as archive:
            with archive.open(sheet._worksheet_path) as stream:
                for _, node in ElementTree.iterparse(stream, events=('end',)):
                    if node.tag == namespace + 'row':
                        index = int(node.attrib.get('r', '0'))
                        if row <= index <= last_row:
                            if node.attrib.get('hidden') == '1': hidden_rows.append(index)
                            if 'ht' in node.attrib: row_heights[str(index)] = bounded(float(node.attrib['ht']) * 1.3333, 20, 120)
                    elif node.tag == namespace + 'col':
                        for index in range(max(col, int(node.attrib.get('min', '1'))), min(last_col, int(node.attrib.get('max', '1'))) + 1):
                            if node.attrib.get('hidden') == '1': hidden_cols.append(index)
                            if 'width' in node.attrib: col_widths[str(index)] = bounded(float(node.attrib['width']) * 7 + 5, 42, 300)
                    elif node.tag == namespace + 'mergeCell' and len(merges) < 2000:
                        ref = node.attrib['ref']
                        c1, r1, c2, r2 = range_boundaries(ref)
                        if r1 <= last_row and r2 >= row and c1 <= last_col and c2 >= col:
                            anchor_cell, anchor_value = sheet.cell(r1, c1), cached.cell(r1, c1)
                            merges.append({'ref': ref, 'r1': r1, 'c1': c1, 'r2': r2, 'c2': c2, 'cell': cell_data(anchor_cell, anchor_value, r1, c1)})
                    node.clear()
        return {'kind': 'spreadsheet', 'sheet': name, 'sheets': [{'name': item.title, 'hidden': item.sheet_state != 'visible'} for item in book],
                'row': row, 'column': col, 'rows': last_row - row + 1, 'columns': last_col - col + 1, 'maxRow': max_row, 'maxColumn': max_col,
                'cells': cells, 'merges': merges, 'hiddenRows': hidden_rows, 'hiddenColumns': hidden_cols, 'rowHeights': row_heights, 'columnWidths': col_widths, 'warnings': []}
    finally:
        book.close()
        values.close()


if __name__ == '__main__':
    try:
        path, kind = sys.argv[1:3]
        options = json.loads(sys.argv[3])
        data = Path(path).read_bytes()
        if not data or len(data) > 50 * 1024 * 1024:
            raise ValueError('文件必须为 1 字节至 50 MB')
        validate(BytesIO(data), kind)
        result = word_snapshot(data, options) if kind == 'document' else excel_snapshot(data, options)
        result['sha256'] = hashlib.sha256(data).hexdigest()
        print(json.dumps(result, ensure_ascii=True))
    except Exception as error:
        print(str(error), file=sys.stderr)
        sys.exit(1)
