---
name: pk-boq
description: Core BOQ/BQ processing for standardization, single-source normalization, multi-designer comparison, merged summaries, consistency checks, and keyword-based extraction. Use for BOQ standardization and cost-management analysis.
---

# PK BOQ Core

Use this skill for BOQ/BQ standardization and comparison work.

## Main Tasks

| Task | Script |
|---|---|
| Standardize a BOQ | `scripts/merge_boq.py` |
| Compare multiple BOQs | `scripts/compare_boq.py` |
| Merge all designer/tender BOQs | `scripts/merge_all_institutes.py` |
| Check BOQ consistency | `scripts/check_boq_consistency.py` |
| Extract items by keyword | `scripts/extract_boq_by_keyword.py` |

## Workflow

1. Use `excel-ast` first if the source workbook structure is unknown.
2. Normalize each source BOQ before comparison.
3. Compare item codes, descriptions, quantities, units, and amounts.
4. Flag unmatched items, quantity gaps, missing descriptions, and scope differences.
5. Produce English reports and Excel outputs.

## Output Standard

Use these core columns when possible:

- Item No
- Description
- Unit
- Quantity
- Rate
- Amount
- Remarks

## Safety Rules

- Do not overwrite source BOQ files.
- Keep original descriptions traceable.
- Treat formula and quantity changes as high risk.
- Verify large differences against source files before reporting conclusions.
