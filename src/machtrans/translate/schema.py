from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from pydantic import BaseModel, ConfigDict, Field, ValidationError, field_validator


class SentenceSpanRecord(BaseModel):
    model_config = ConfigDict(extra="forbid")

    start: int
    end: int
    text: str


class TranslationUnitRecord(BaseModel):
    """JSONL schema for saved translation intermediate records."""

    model_config = ConfigDict(extra="allow")

    unit_id: str
    location: str
    raw_text: str
    sentences: list[str]
    sentence_spans: list[SentenceSpanRecord] = Field(default_factory=list)
    is_table_cell: bool = False
    fr_sentences: list[str] = Field(default_factory=list)

    @field_validator("sentences", "fr_sentences", mode="before")
    @classmethod
    def _coerce_text_list(cls, value: Any) -> list[str]:
        if value is None:
            return []
        if not isinstance(value, list):
            raise ValueError("must be a list")
        return [str(item) for item in value]


def record_to_json_line(record: TranslationUnitRecord) -> str:
    return record.model_dump_json(ensure_ascii=False)


def load_translation_unit_records(jsonl_path: Path) -> list[TranslationUnitRecord]:
    records: list[TranslationUnitRecord] = []
    with jsonl_path.open("r", encoding="utf-8") as handle:
        for line_number, line in enumerate(handle, start=1):
            stripped = line.strip()
            if not stripped:
                continue
            try:
                records.append(TranslationUnitRecord.model_validate_json(stripped))
            except ValidationError as exc:
                raise ValueError(f"{jsonl_path}:{line_number}: invalid translation record") from exc
    return records


def write_translation_unit_records(
    jsonl_path: Path,
    records: list[TranslationUnitRecord],
) -> None:
    jsonl_path.parent.mkdir(parents=True, exist_ok=True)
    with jsonl_path.open("w", encoding="utf-8") as handle:
        for record in records:
            handle.write(record_to_json_line(record) + "\n")


def parse_translation_unit_line(line: str, *, line_number: int | None = None) -> TranslationUnitRecord:
    try:
        return TranslationUnitRecord.model_validate_json(line)
    except ValidationError as exc:
        location = f"Line {line_number}: " if line_number is not None else ""
        raise ValueError(f"{location}invalid translation record") from exc


def dump_translation_unit_dict(record: TranslationUnitRecord) -> dict[str, Any]:
    return json.loads(record_to_json_line(record))
