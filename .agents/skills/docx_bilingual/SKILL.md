---
name: docx-bilingual
description: Translate DOCX documents into bilingual Word files while preserving WordprocessingML structure, paragraph/run styling, footers, footnotes, and sentence-level translation mapping. Use for Word files that need French-over-Chinese or other bilingual DOCX output with JSONL export/verify/apply workflow.
---

# DOCX Bilingual Workflow

This folder contains the reusable workflow for turning a Chinese `.docx` into a French-over-Chinese bilingual `.docx` while keeping WordprocessingML structure intact.

This skill does not generate document context, term summaries, dynamic glossaries, or model-based review prompts. Translation quality is handled by the agent or human reviewer filling and checking `fr_sentences`.

## Rules

- Translate only visible text from `word/document.xml`.
- Keep page-number fields in footer XML untouched.
- Keep empty footnotes and endnotes untouched.
- Rebuild each translated paragraph as `FR + line break + ZH`.
- For multi-sentence paragraphs, write back `FR1/ZH1/FR2/ZH2` in order.
- French lines inherit the first visible run style of the source sentence.
- Chinese lines preserve the original run-level styles and text slices.
- Do not change numeric amounts, units, item codes, or table values unless translation requires it.

## Commands

- `poetry run machtrans docx-bilingual export <input.docx> <output.jsonl>`
  - Exports translation units with sentence splits and empty `fr_sentences`.
- `poetry run machtrans docx-bilingual verify <input.docx> <translations.jsonl>`
  - Validates translation-record counts and checks that the source package contains the expected XML parts.
- `poetry run machtrans docx-bilingual apply <input.docx> <translations.jsonl> --output-docx <output.docx>`
  - Applies `fr_sentences` back into the source document and creates a bilingual `.docx`.
- `poetry run machtrans docx-bilingual merge-chunks <chunks_dir> <output.jsonl>`
  - Concatenates `chunk_*.jsonl` files back into a single translation file after parallel translation.

## Translation JSONL Contract

Each line must include:

```json
{
  "unit_id": "unit-0001",
  "location": "body/p[0]",
  "raw_text": "原文",
  "sentences": ["句子1", "句子2"],
  "fr_sentences": ["Phrase 1", "Phrase 2"]
}
```

`fr_sentences` length must exactly match `sentences` length.

## Validation

1. Export units from the source document.
2. Fill every `fr_sentences` entry with French only.
3. Review the JSONL manually or with an agent before applying.
4. Run `poetry run machtrans docx-bilingual verify ...` before applying translations.
5. Apply translations with `poetry run machtrans docx-bilingual apply ...` and open the output `.docx` in Word or WPS for a spot check.

## Review Checklist

- French lines contain no residual Chinese text.
- Sentence counts match: one French sentence for each source sentence.
- Numbers, table amounts, units, item codes, and PK references are preserved.
- Engineering terms are consistent within the document.
- Existing French source text is normalized only when needed; do not invent extra context.
