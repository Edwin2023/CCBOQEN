---
name: excel-ast
description: Convert existing Excel workbooks to and from a structured JSON AST while preserving formulas, merged cells, number formats, VBA, and workbook layout. Use for workbook inspection, sheet/range extraction, semantic table detection, and targeted write-back changes.
---

# Excel AST

Use this skill when the user needs to understand or safely modify an existing Excel workbook.

## Default Workflow

1. Run `scripts/excel_to_ast.py` in `workbook_summary` mode to inspect workbook structure.
2. Use `sheet_ast` for a specific sheet or range.
3. Use `semantic_analysis` to identify headers, data tables, summary rows, and formula columns.
4. For modifications, create a small JSON modification plan.
5. Run `scripts/ast_to_excel.py` with `--dry-run` first, then write to a new output workbook.

## Commands

```bash
python scripts/excel_to_ast.py "input.xlsx" --mode workbook_summary
python scripts/excel_to_ast.py "input.xlsx" --mode sheet_ast --sheet "Sheet1" --range "A1:Z300" -o ast.json
python scripts/excel_to_ast.py "input.xlsx" --mode semantic_analysis --sheet "Sheet1" -o semantic.json
python scripts/ast_to_excel.py "input.xlsx" --plan plan.json --dry-run
python scripts/ast_to_excel.py "input.xlsx" --plan plan.json -o output.xlsx --backup
```

## Safety Rules

- Do not overwrite the source workbook.
- Do not remove formulas unless the user explicitly asks.
- Do not remove merged cells.
- Do not rewrite the whole workbook for a small change.
- For large workbooks, always narrow by sheet, range, or row limit.
- Preserve VBA when the source file is `.xlsm`.

## Typical Prompt

```text
Use excel-ast to inspect this Excel BQ file first. Preserve formulas, merged cells, number formats, and the original layout. Start with workbook_summary, then analyze the target sheet only.
```
