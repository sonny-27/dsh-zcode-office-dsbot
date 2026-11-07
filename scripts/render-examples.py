"""Render original examples with separately installed LibreOffice and PDFium."""
import os
import subprocess
import tempfile
from pathlib import Path
from contextlib import closing
import pypdfium2 as pdfium

root = Path(__file__).resolve().parents[1]
soffice = os.environ.get('DSH_OFFICE_SOFFICE', 'soffice')
for slug, extension in [('project-review', 'docx'), ('project-budget', 'xlsx'), ('project-brief', 'pptx')]:
    assets = root / 'skills' / ('artifact-template-' + slug) / 'assets'
    with tempfile.TemporaryDirectory(prefix='dsh-office-example-') as temporary:
        directory = Path(temporary)
        subprocess.run([soffice, '-env:UserInstallation=' + (directory / 'profile').as_uri(), '--headless', '--convert-to', 'pdf', '--outdir', str(directory), str(assets / ('reference.' + extension))], check=True, timeout=90, capture_output=True)
        with closing(pdfium.PdfDocument(directory / 'reference.pdf')) as document:
            with closing(document[0]) as page:
                with closing(page.render(scale=1.3)) as bitmap:
                    bitmap.to_pil().save(assets / 'preview.png')
print('Rendered all original template previews from real reference files.')
