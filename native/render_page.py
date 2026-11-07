"""Rasterize one requested PDF page without changing the source PPTX."""
import sys
from contextlib import closing
from pathlib import Path

import pypdfium2 as pdfium


def main():
    pdf_path, page_number, output_path = sys.argv[1:4]
    with closing(pdfium.PdfDocument(pdf_path)) as document:
        index = int(page_number) - 1
        if index < 0 or index >= len(document):
            raise ValueError("Requested page is outside the PDF")
        with closing(document[index]) as page:
            scale = min(2.0, 2048 / max(page.get_size()))
            with closing(page.render(scale=scale)) as bitmap:
                image = bitmap.to_pil()
                image.save(output_path, format="PNG")
                image.close()


if __name__ == "__main__":
    main()
