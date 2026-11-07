"""Read-only worksheet compatibility with generated non-business workbooks."""
import sys
import unittest
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZipFile

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'native'))
from inspect_content import excel_snapshot
from template_assets import validate
from openpyxl import Workbook

MAIN = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
TYPES = '{http://schemas.openxmlformats.org/package/2006/content-types}'


def fixture(dimension=None, empty=False, merged=False, default_type=False):
    book = Workbook()
    sheet = book.active
    if not empty:
        sheet['B2'] = 'Isolated title'
        sheet['C8'] = 25
        sheet['D9'] = '=C8*2'
    if merged:
        sheet.merge_cells('B2:F3')
    original = BytesIO()
    book.save(original)
    book.close()
    result = BytesIO()
    with ZipFile(original) as source, ZipFile(result, 'w') as output:
        for entry in source.infolist():
            data = source.read(entry.filename)
            if entry.filename == 'xl/worksheets/sheet1.xml':
                xml = ElementTree.fromstring(data)
                node = xml.find(MAIN + 'dimension')
                if node is not None:
                    if dimension is None:
                        xml.remove(node)
                    else:
                        node.set('ref', dimension)
                if merged:
                    # A producer need not serialize blank merged-cell placeholders.
                    for row in xml.findall(MAIN + 'sheetData/' + MAIN + 'row'):
                        for cell in list(row):
                            if cell.find(MAIN + 'v') is None and cell.find(MAIN + 'is') is None and cell.find(MAIN + 'f') is None:
                                row.remove(cell)
                data = ElementTree.tostring(xml)
            elif entry.filename == '[Content_Types].xml' and default_type:
                xml = ElementTree.fromstring(data)
                workbook = next(node for node in xml if node.get('PartName') == '/xl/workbook.xml')
                xml.remove(workbook)
                for node in list(xml):
                    if node.tag == TYPES + 'Default' and node.get('Extension') == 'xml':
                        xml.remove(node)
                xml.append(ElementTree.Element(TYPES + 'Default', Extension='xml', ContentType=workbook.get('ContentType')))
                data = ElementTree.tostring(xml)
            output.writestr(entry, data)
    return result.getvalue()


class WorksheetBoundsTests(unittest.TestCase):
    def test_missing_dimensions_preserve_all_cells_and_formula(self):
        data = fixture()
        result = excel_snapshot(data, {})
        self.assertEqual((result['maxRow'], result['maxColumn']), (9, 4))
        self.assertEqual(result['cells'][1][1]['text'], 'Isolated title')
        self.assertEqual(result['cells'][8][3]['formula'], '=C8*2')

    def test_incorrect_a1_dimension_does_not_hide_real_content(self):
        result = excel_snapshot(fixture(dimension='A1'), {})
        self.assertEqual((result['maxRow'], result['maxColumn']), (9, 4))
        self.assertEqual(result['cells'][7][2]['text'], '25')

    def test_default_type_and_missing_dimensions_work_together(self):
        data = fixture(default_type=True)
        validate(BytesIO(data), 'spreadsheet')
        self.assertEqual(excel_snapshot(data, {})['cells'][1][1]['text'], 'Isolated title')

    def test_empty_unsized_sheet_is_a_valid_blank_viewport(self):
        result = excel_snapshot(fixture(empty=True), {})
        self.assertEqual((result['maxRow'], result['maxColumn']), (1, 1))
        self.assertEqual(result['cells'][0][0]['text'], '')

    def test_merges_extend_the_bounds_without_blank_placeholders(self):
        result = excel_snapshot(fixture(merged=True), {})
        self.assertEqual(result['maxColumn'], 6)
        self.assertEqual(result['merges'][0]['ref'], 'B2:F3')

    def test_merge_only_sheet_has_a_complete_blank_grid(self):
        result = excel_snapshot(fixture(empty=True, merged=True), {})
        self.assertEqual((result['maxRow'], result['maxColumn']), (3, 6))
        self.assertEqual([len(row) for row in result['cells']], [6, 6, 6])
        self.assertEqual(result['cells'][2][5]['address'], 'F3')

    def test_explicit_window_is_bounded_by_recovered_dimensions(self):
        result = excel_snapshot(fixture(), {'row': 8, 'column': 3, 'rows': 1, 'columns': 1})
        self.assertEqual((result['rows'], result['columns']), (1, 1))
        self.assertEqual(result['cells'][0][0]['address'], 'C8')


if __name__ == '__main__':
    unittest.main()
