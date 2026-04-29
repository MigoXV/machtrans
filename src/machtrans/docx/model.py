from __future__ import annotations

from dataclasses import asdict, dataclass
from typing import Any, Literal


FragmentKind = Literal["text", "tab", "br"]


@dataclass(frozen=True)
class SentenceSpan:
    start: int
    end: int
    text: str


@dataclass(frozen=True)
class ParagraphFragment:
    kind: FragmentKind
    start: int
    end: int
    text: str
    run_index: int
    text_index: int


@dataclass(frozen=True)
class ParagraphUnit:
    unit_id: str
    location: str
    raw_text: str
    sentences: list[SentenceSpan]
    is_table_cell: bool

    def to_record(self) -> dict[str, Any]:
        record = asdict(self)
        record["sentences"] = [span.text for span in self.sentences]
        record["sentence_spans"] = [asdict(span) for span in self.sentences]
        return record


@dataclass(frozen=True)
class TranslationRecord:
    unit_id: str
    fr_sentences: list[str]

