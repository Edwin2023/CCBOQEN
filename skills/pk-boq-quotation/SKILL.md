---
name: pk-boq-quotation
description: Supplier quotation processing for BOQ/BQ workflows, including quotation extraction, comparison, missing-item checks, unit mismatch checks, abnormal-rate review, and Q&A classification.
---

# PK BOQ Quotation

Use this skill when comparing supplier or subcontractor quotations against a main BQ/BOQ.

## Main Tasks

- Match quotation items to BOQ items.
- Identify missing items and extra items.
- Check unit mismatches and quantity differences.
- Flag abnormal high or low rates.
- Build quotation comparison tables.
- Classify tender Q&A and commercial clarifications when required.

## Workflow

1. Inspect the main BQ with `excel-ast` if structure is unclear.
2. Normalize the BOQ using `pk-boq` where required.
3. Extract supplier quotation items.
4. Match by item number, description, unit, and package context.
5. Produce an English comparison output for cost review.

## Output Columns

- BOQ Item No
- BOQ Description
- BOQ Unit
- BOQ Quantity
- Supplier
- Quoted Description
- Quoted Unit
- Quoted Rate
- Quoted Amount
- Match Status
- Risk / Comment

Do not overwrite source quotation files.
