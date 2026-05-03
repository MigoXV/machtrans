from __future__ import annotations

import json
import logging
from pathlib import Path

import typer

from machtrans.docx.bilingual_docx import (
    apply_translation_jsonl,
    export_translation_units,
    make_default_output_path,
    merge_translation_chunks,
    verify_translation_jsonl,
)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s [%(name)s] %(message)s",
)
logger = logging.getLogger(__name__)

app = typer.Typer(help="MachTrans document translation utilities.")
docx_bilingual_app = typer.Typer(
    help="Export, verify, merge, and apply French-over-Chinese DOCX JSONL translations."
)
app.add_typer(docx_bilingual_app, name="docx-bilingual")


@docx_bilingual_app.command("export")
def docx_bilingual_export(
    input_docx: Path = typer.Argument(
        ...,
        help="Source DOCX file.",
        envvar="MACHTRANS_DOCX_INPUT",
    ),
    output_jsonl: Path = typer.Argument(
        ...,
        help="Output JSONL translation units file.",
        envvar="MACHTRANS_DOCX_UNITS",
    ),
) -> None:
    logger.info("Exporting DOCX translation units: %s -> %s", input_docx, output_jsonl)
    count = export_translation_units(input_docx, output_jsonl)
    logger.info("Exported %s translation units", count)
    typer.echo(f"Exported {count} translation units to {output_jsonl}")


@docx_bilingual_app.command("verify")
def docx_bilingual_verify(
    input_docx: Path = typer.Argument(
        ...,
        help="Source DOCX file.",
        envvar="MACHTRANS_DOCX_INPUT",
    ),
    translations_jsonl: Path = typer.Argument(
        ...,
        help="Filled translation JSONL file.",
        envvar="MACHTRANS_DOCX_TRANSLATIONS",
    ),
) -> None:
    logger.info("Verifying DOCX translations: %s with %s", input_docx, translations_jsonl)
    result = verify_translation_jsonl(input_docx, translations_jsonl)
    logger.info(
        "Verification completed: expected=%s records=%s missing=%s mismatched=%s",
        result["expected_records"],
        result["translation_records"],
        len(result["missing_unit_ids"]),
        len(result["mismatched_unit_ids"]),
    )
    typer.echo(json.dumps(result, ensure_ascii=False, indent=2))


@docx_bilingual_app.command("apply")
def docx_bilingual_apply(
    input_docx: Path = typer.Argument(
        ...,
        help="Source DOCX file.",
        envvar="MACHTRANS_DOCX_INPUT",
    ),
    translations_jsonl: Path = typer.Argument(
        ...,
        help="Filled translation JSONL file.",
        envvar="MACHTRANS_DOCX_TRANSLATIONS",
    ),
    output_docx: Path | None = typer.Option(
        None,
        "--output-docx",
        "-o",
        help="Output bilingual DOCX file. Defaults to *_fr-zh-bilingual.docx.",
        envvar="MACHTRANS_DOCX_OUTPUT",
    ),
) -> None:
    resolved_output = output_docx or make_default_output_path(input_docx)
    logger.info(
        "Applying DOCX translations: %s + %s -> %s",
        input_docx,
        translations_jsonl,
        resolved_output,
    )
    result = apply_translation_jsonl(input_docx, translations_jsonl, resolved_output)
    logger.info("Wrote bilingual DOCX with %s units", result["unit_count"])
    typer.echo(f"Wrote bilingual DOCX to {resolved_output} ({result['unit_count']} units)")


@docx_bilingual_app.command("merge-chunks")
def docx_bilingual_merge_chunks(
    chunks_dir: Path = typer.Argument(
        ...,
        help="Directory containing chunk_*.jsonl files.",
        envvar="MACHTRANS_DOCX_CHUNKS_DIR",
    ),
    output_jsonl: Path = typer.Argument(
        ...,
        help="Merged output JSONL file.",
        envvar="MACHTRANS_DOCX_TRANSLATIONS",
    ),
) -> None:
    logger.info("Merging DOCX translation chunks: %s -> %s", chunks_dir, output_jsonl)
    result = merge_translation_chunks(chunks_dir, output_jsonl)
    logger.info(
        "Merged %s chunks with %s lines",
        result["chunk_count"],
        result["line_count"],
    )
    typer.echo(
        f"Merged {result['chunk_count']} chunks ({result['line_count']} lines) into {output_jsonl}"
    )


if __name__ == "__main__":
    app()
