---
name: translation-agent
description: Engineering translation workflow for BOQ, BQ, tender, cost, and construction documents. Use for glossary-aware translation, review, and polishing of technical spreadsheet or document content.
---

# Translation Agent

Use this skill for engineering and cost-management translation tasks.

## Supported Work

- Translate BOQ/BQ descriptions.
- Translate tender clarifications and commercial notes.
- Maintain glossary consistency across repeated items.
- Preserve item numbers, standards, model numbers, formulas, quantities, and units.

## Excel Workflow

1. Inspect workbook structure with `excel-ast` if the layout is unclear.
2. Identify source and target columns.
3. Keep the original text column unchanged.
4. Write translated text into a new adjacent column or a new output workbook.
5. Run a terminology and repeated-term review before final output.

## Output Rules

- Do not translate item numbers, drawing numbers, standards, model names, or formulas.
- Keep units and quantities unchanged.
- Use construction and quantity-surveying terminology.
- For public/local use, produce English-facing outputs unless the user requests another target language.
