---
name: xlsx
description: Create and edit Excel workbooks, build formatted spreadsheet outputs, perform regular workbook transformations, and generate new BQ/BOQ analysis files. Use excel-ast first when the task starts from a large existing workbook that must be preserved.
---

# XLSX Workbook Builder

Use this skill for creating new Excel files and performing regular spreadsheet edits.

## Use Cases

- Build clean Excel outputs from structured data.
- Create comparison tables, inquiry schedules, and quotation summaries.
- Apply formatting, formulas, widths, filters, and freeze panes.
- Recalculate or inspect formulas when available local tools support it.

## Rule of Thumb

Use `excel-ast` first when the workbook is an existing client BQ/BOQ file and format preservation matters. Use `xlsx` when creating a new workbook or producing a clean derived output.

## Output Requirements

- Use English worksheet names and headers unless the user requests otherwise.
- Preserve source values and formulas when editing existing files.
- Write outputs to a new file path.
- Keep number formats suitable for cost management: quantities, rates, amounts, and percentages.
