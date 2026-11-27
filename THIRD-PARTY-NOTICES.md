# External Dependencies

This repository does not replace dependency licenses. Use each installed package's original LICENSE/NOTICE. Dependencies are resolved from their registries, not copied from a private DSH migration snapshot.

| Component | Role | Declared upstream license/reference |
| --- | --- | --- |
| js-yaml | Template metadata | MIT, https://github.com/nodeca/js-yaml |
| DSH packages / Cordis | External host and test SDK | MIT, https://github.com/deepseek-ai/deepseek-harness |
| React / React DOM / Scheduler | Host-provided on DSH. Bundled for the DSBot settings and workspace view, with their MIT notice included in the generated script. | MIT, https://github.com/facebook/react |
| Playwright | Development-only browser tests | Apache-2.0, https://github.com/microsoft/playwright |
| python-docx | DOCX content | MIT, https://github.com/python-openxml/python-docx |
| python-pptx | PPTX content | MIT, https://github.com/scanny/python-pptx |
| openpyxl | XLSX content | MIT, https://openpyxl.readthedocs.io/ |
| Pillow | Image decoding and original example artwork | HPND and separately licensed components, https://python-pillow.org/ |
| pypdfium2 / PDFium | PDF rasterization | Apache-2.0 or BSD-3-Clause wrapper; PDFium BSD-style and third-party notices, https://github.com/pypdfium2-team/pypdfium2 |
| ReportLab | Optional PDF creation recipe | BSD-style, https://www.reportlab.com/ |
| LibreOffice | Separately installed rendering application | MPL-2.0 and component notices, https://www.libreoffice.org/about-us/licenses/ |

Python packages and their native wheels are not vendored here. Installing pypdfium2 also installs PDFium; retain the wheel's distributed license files. A root Apache-2.0 grant does not supersede those independent terms. The table is a dependency/source record, not a legal opinion on every transitive dependency.
