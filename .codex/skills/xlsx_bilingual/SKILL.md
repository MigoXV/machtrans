---
name: xlsx-bilingual
description: Translate visible XLSX cell text into a bilingual workbook while preserving workbook structure and cell formatting. Use for Excel files that need translated text above the original text, with JSONL export/verify/apply workflow and external API translation.
---

# XLSX Bilingual Workflow

This folder contains a reusable workflow for turning an `.xlsx` workbook into a bilingual workbook while preserving sheets, formulas, merges, styles, row/column sizes, and workbook structure.

## Rules

- Translate only visible string values in visible worksheets.
- Skip formulas, empty cells, numbers, booleans, dates, code-only labels, and hidden rows/columns.
- For merged cells, translate only the top-left anchor cell.
- Keep all numeric values and formulas untouched.
- Rebuild each translated cell as `TARGET + line break + SOURCE`; for French-to-Chinese work this is `ZH + line break + FR`.
- Preserve the source cell style and enable wrap text on translated cells.
- Do not rename sheets unless the user explicitly asks.

## Scripts

- `export_units.py <input.xlsx> <output.jsonl>`
  - Exports translatable cell records with empty `target_text`.
- `verify_xlsx.py <input.xlsx> <translations.jsonl>`
  - Validates record count, cell locations, source text, target text, and package readability.
- `apply_translations.py <input.xlsx> <translations.jsonl> [output.xlsx]`
  - Applies `target_text` back into copied workbook cells and creates a bilingual `.xlsx`.

## Translation JSONL Contract

Each line must include:

```json
{
  "unit_id": "unit-0001",
  "sheet": "Sheet1",
  "coordinate": "B3",
  "raw_text": "Texte source",
  "target_text": "目标译文"
}
```

`target_text` must be a non-empty string for every exported record before applying.

## Validation

1. Export units from the source workbook.
2. Fill every `target_text` entry using the requested target language.
3. Run `verify_xlsx.py` before applying translations.
4. Apply translations.
5. Re-open the output workbook with `openpyxl` and spot-check that translated cells are `target_text`, line break, `raw_text`.
