---
name: Spreadsheets
description: Create and revise editable Excel workbooks for the DSH Office workbench.
---

# Excel

Original minimal recipe.

- Read every requested sheet and range before changing it. Use an already installed spreadsheet tool or openpyxl. Preserve formulas, merges, validation, hidden rows/columns and formatting outside the requested range.
- Use only supplied business values. Label sample data clearly. Keep formula dependencies intact and never replace formulas with guessed results.
- Check a provided file SHA256 and sheet/A1 anchors against the current workbook. If the file changed, relocate from the source; do not blindly apply stale coordinates.
- Save to a new XLSX path, not the template. Reopen and inspect sheets, formula strings, number formats and modified values. openpyxl does not recalculate formulas; disclose whether a real calculation engine checked results.
- Do not run macros, refresh network links or install software without separate permission. For template-library import, first remove sensitive business data with the user's approval, then call office_templates; import itself is a byte-preserving copy, not anonymization.
