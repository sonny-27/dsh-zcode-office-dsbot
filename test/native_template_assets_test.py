"""Synthetic OPC packages only, without production documents or services."""
import sys
import unittest
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'native'))
from template_assets import validate

NAMESPACE = 'http://schemas.openxmlformats.org/package/2006/content-types'
PARTS = {
    'document': ('word/document.xml', 'wordprocessingml.document.main+xml'),
    'spreadsheet': ('xl/workbook.xml', 'spreadsheetml.sheet.main+xml'),
    'presentation': ('ppt/presentation.xml', 'presentationml.presentation.main+xml'),
}


def mime(kind):
    return 'application/vnd.openxmlformats-officedocument.' + PARTS[kind][1]


def package(kind, declarations, namespace=NAMESPACE, extra=None):
    stream = BytesIO()
    with ZipFile(stream, 'w') as archive:
        archive.writestr('[Content_Types].xml', f'<Types xmlns="{namespace}">{declarations}</Types>')
        archive.writestr(PARTS[kind][0], '<root/>')
        for name, data in (extra or {}).items():
            archive.writestr(name, data)
    stream.seek(0)
    return stream


def default(kind, extension='xml'):
    return f'<Default Extension="{extension}" ContentType="{mime(kind)}"/>'


def override(kind, content_type=None):
    return f'<Override PartName="/{PARTS[kind][0]}" ContentType="{content_type or mime(kind)}"/>'


class ContentTypeTests(unittest.TestCase):
    def test_override_for_all_office_formats(self):
        for kind in PARTS:
            with self.subTest(kind=kind):
                self.assertTrue(validate(package(kind, override(kind)), kind)['allowPreview'])

    def test_extension_default_for_all_office_formats(self):
        for kind in PARTS:
            with self.subTest(kind=kind):
                self.assertTrue(validate(package(kind, default(kind)), kind)['allowPreview'])

    def test_default_extension_matching_is_case_insensitive(self):
        self.assertTrue(validate(package('spreadsheet', default('spreadsheet', 'XML')), 'spreadsheet')['allowPreview'])

    def test_override_has_priority_over_default(self):
        for kind in PARTS:
            with self.subTest(kind=kind):
                declarations = '<Default Extension="xml" ContentType="application/xml"/>' + override(kind)
                self.assertTrue(validate(package(kind, declarations), kind)['allowPreview'])

    def test_incompatible_override_cannot_fall_back_to_valid_default(self):
        declarations = default('spreadsheet') + override('spreadsheet', mime('document'))
        with self.assertRaisesRegex(ValueError, '主文档类型声明无效'):
            validate(package('spreadsheet', declarations), 'spreadsheet')

    def test_suffix_lookalike_is_rejected(self):
        declarations = override('spreadsheet', 'application/invalid.spreadsheetml.sheet.main+xml')
        with self.assertRaisesRegex(ValueError, '主文档类型声明无效'):
            validate(package('spreadsheet', declarations), 'spreadsheet')

    def test_macro_type_is_rejected(self):
        declarations = override('spreadsheet', 'application/vnd.ms-excel.sheet.macroEnabled.main+xml')
        with self.assertRaisesRegex(ValueError, '主文档类型声明无效'):
            validate(package('spreadsheet', declarations), 'spreadsheet')

    def test_macro_payload_is_rejected_even_with_valid_default(self):
        with self.assertRaisesRegex(ValueError, '不支持宏文件'):
            validate(package('spreadsheet', default('spreadsheet'), extra={'xl/vbaProject.bin': b'mock'}), 'spreadsheet')

    def test_duplicate_defaults_are_rejected(self):
        with self.assertRaisesRegex(ValueError, '类型声明重复'):
            validate(package('spreadsheet', default('spreadsheet') + default('spreadsheet', 'XML')), 'spreadsheet')

    def test_duplicate_overrides_are_rejected(self):
        with self.assertRaisesRegex(ValueError, '类型声明重复'):
            validate(package('spreadsheet', override('spreadsheet') * 2), 'spreadsheet')

    def test_missing_type_is_rejected(self):
        with self.assertRaisesRegex(ValueError, '主文档类型声明无效'):
            validate(package('spreadsheet', ''), 'spreadsheet')

    def test_wrong_namespace_is_rejected(self):
        with self.assertRaisesRegex(ValueError, '类型声明命名空间无效'):
            validate(package('spreadsheet', default('spreadsheet'), namespace='urn:invalid'), 'spreadsheet')

    def test_external_relationship_still_skips_automatic_rendering(self):
        relationships = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="hyperlink" TargetMode="External" Target="https://example.invalid/"/></Relationships>'
        data = package('spreadsheet', default('spreadsheet'), extra={'xl/_rels/workbook.xml.rels': relationships})
        self.assertFalse(validate(data, 'spreadsheet')['allowPreview'])


if __name__ == '__main__':
    unittest.main()
