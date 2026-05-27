---
name: pk-boq-inquiry
description: Split BOQs into inquiry packages, distribute inquiry-related document sets, extract major materials, and build market inquiry schedules from BOQ data.
---

# PK BOQ Inquiry

Use this skill when the user needs inquiry packages or material inquiry schedules from a BOQ/BQ file.

## Main Tasks

| Task | Script or Workflow |
|---|---|
| Split BOQ into inquiry packages | `../pk-boq/scripts/split_inquiry_boq.py` |
| Extract major materials | `../pk-boq/scripts/build_inquiry_materials.py` |
| Prepare inquiry schedule | `build_inquiry_materials.py` workflow |
| Prepare package structure | Manual file distribution workflow |

## Recommended Workflow

1. Use `excel-ast` to inspect the BOQ structure.
2. Identify sections, trades, packages, and material-heavy items.
3. Split the BOQ by trade or subcontract package.
4. Extract major materials and consolidate similar items.
5. Produce supplier-facing inquiry tables in English.

## Output Requirements

- Package name
- Item No
- Description
- Unit
- Quantity
- Specification or project feature
- Remarks
- Source sheet or source section

Do not overwrite the source BOQ.
