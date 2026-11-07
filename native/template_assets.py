import json
import re
import sys
import zipfile
from contextlib import closing
from pathlib import Path
from urllib.parse import unquote, urlparse
from xml.etree import ElementTree

def part_content_type(types, part):
    namespace = '{http://schemas.openxmlformats.org/package/2006/content-types}'
    if types.tag != namespace + 'Types':
        raise ValueError('Office 类型声明命名空间无效')
    overrides = [item.attrib.get('ContentType', '') for item in types
                 if item.tag == namespace + 'Override' and item.attrib.get('PartName') == '/' + part]
    extension = part.rsplit('.', 1)[-1].lower()
    defaults = [item.attrib.get('ContentType', '') for item in types
                if item.tag == namespace + 'Default' and item.attrib.get('Extension', '').lower() == extension]
    if len(overrides) > 1 or len(defaults) > 1:
        raise ValueError('Office 主文档类型声明重复')
    # OPC overrides win; otherwise the part's extension uses its default type.
    return overrides[0] if overrides else defaults[0] if defaults else ''


def validate(path, kind):
    if kind == 'png':
        from PIL import Image
        with Image.open(path) as image:
            if image.format != 'PNG' or image.width * image.height > 40000000:
                raise ValueError('预览必须为不超过 4000 万像素的 PNG')
            image.verify()
        return {'allowPreview': True}
    if kind == 'pdf':
        import pypdfium2 as pdfium
        with closing(pdfium.PdfDocument(path)) as document:
            if len(document) < 1:
                raise ValueError('PDF 为空')
            with closing(document[0]) as page:
                if min(page.get_size()) <= 0:
                    raise ValueError('PDF 页面尺寸无效')
        return {'allowPreview': True}
    required = {'document': 'word/document.xml', 'spreadsheet': 'xl/workbook.xml', 'presentation': 'ppt/presentation.xml'}[kind]
    with zipfile.ZipFile(path) as archive:
        entries = archive.infolist()
        names = [entry.filename for entry in entries]
        if any(unquote(name).startswith(('/', '\\')) or '\\' in unquote(name) or ':' in unquote(name) or '..' in unquote(name).split('/') for name in names):
            raise ValueError('Office 压缩包路径无效')
        if len(entries) > 30000 or len(set(names)) != len(names) or sum(entry.file_size for entry in entries) > 250 * 1024 * 1024:
            raise ValueError('Office 压缩内容过大或条目重复')
        if any(entry.flag_bits & 1 for entry in entries):
            raise ValueError('不支持加密 Office 文件')
        if '[Content_Types].xml' not in names or required not in names:
            raise ValueError('文件内容与 Office 扩展名不匹配')
        if archive.getinfo(required).file_size > 32 * 1024 * 1024:
            raise ValueError('Office 主文档 XML 过大')
        main = ElementTree.fromstring(archive.read(required))
        if any('vbaproject' in name.lower() for name in names):
            raise ValueError('不支持宏文件，请先另存为无宏版本')
        if archive.getinfo('[Content_Types].xml').file_size > 1024 * 1024:
            raise ValueError('Office 类型声明过大')
        types = ElementTree.fromstring(archive.read('[Content_Types].xml'))
        main_type = {'document': 'wordprocessingml.document.main+xml', 'spreadsheet': 'spreadsheetml.sheet.main+xml', 'presentation': 'presentationml.presentation.main+xml'}[kind]
        if part_content_type(types, required) != 'application/vnd.openxmlformats-officedocument.' + main_type:
            raise ValueError('Office 主文档类型声明无效')
        relationships = [entry for entry in entries if entry.filename.endswith('.rels')]
        if sum(entry.file_size for entry in relationships) > 8 * 1024 * 1024:
            raise ValueError('Office 关系元数据过大')
        external = any('embeddings/' in name.lower() or name.lower().endswith('/connections.xml') for name in names)
        if kind == 'document':
            for node in main.iter():
                field = (node.text or '') if node.tag.endswith('}instrText') else ' '.join(node.attrib.values()) if node.tag.endswith('}fldSimple') else ''
                if re.search(r'\b(?:DDEAUTO|DDE|INCLUDETEXT|INCLUDEPICTURE|LINK)\b', field, re.I):
                    external = True
        if kind == 'spreadsheet':
            for entry in entries:
                if entry.filename.startswith('xl/worksheets/') and entry.filename.endswith('.xml'):
                    with archive.open(entry) as stream:
                        for _, node in ElementTree.iterparse(stream, events=('end',)):
                            if node.tag.endswith('}f'):
                                formula = node.text or ''
                                if re.search(r'\b(?:WEBSERVICE|RTD|DDE|IMAGE|HYPERLINK|STOCKHISTORY|CUBEVALUE|CUBEMEMBER|IMPORTDATA|IMPORTXML)\s*\(|\[[^\]]+\][^!]*!', formula, re.I):
                                    external = True
                            node.clear()
        for entry in relationships:
            if entry.file_size > 1024 * 1024:
                raise ValueError('Office 关系声明过大')
            links = ElementTree.fromstring(archive.read(entry))
            external = external or any(link.attrib.get('TargetMode') == 'External' or urlparse(link.attrib.get('Target', '')).scheme or link.attrib.get('Target', '').startswith(('//', '\\')) for link in links)
        return {'allowPreview': not external, **({'reason': '文件含外部关系或嵌入对象，未自动渲染；可上传 PNG 预览。'} if external else {})}


if __name__ == '__main__':
    try:
        print(json.dumps(validate(sys.argv[1], sys.argv[2]), ensure_ascii=True))
    except Exception as error:
        print(str(error), file=sys.stderr)
        sys.exit(1)
