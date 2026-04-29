from __future__ import annotations

import re

from machtrans.docx.model import SentenceSpan


SENTENCE_PUNCTUATION = set("。！？；：")
TRAILING_CLOSERS = set("”’」』）》〉】〕）)]} ")
SHORT_TEXT_THRESHOLD = 32


def split_translation_units(text: str) -> list[SentenceSpan]:
    compact = text.strip()
    if not compact:
        return []

    if _should_keep_as_single_unit(compact):
        return [SentenceSpan(start=0, end=len(text), text=text)]

    spans: list[SentenceSpan] = []
    start = 0
    length = len(text)

    for index, char in enumerate(text):
        if char not in SENTENCE_PUNCTUATION:
            continue

        end = index + 1
        while end < length and text[end] in TRAILING_CLOSERS:
            end += 1

        segment = text[start:end]
        if segment.strip():
            spans.append(SentenceSpan(start=start, end=end, text=segment))
        start = end

    if start < length:
        tail = text[start:length]
        if tail.strip():
            spans.append(SentenceSpan(start=start, end=length, text=tail))

    if not spans:
        return [SentenceSpan(start=0, end=len(text), text=text)]

    return spans


def _should_keep_as_single_unit(text: str) -> bool:
    punctuation_count = sum(text.count(mark) for mark in SENTENCE_PUNCTUATION)
    if punctuation_count == 0:
        return True

    if punctuation_count == 1 and len(re.sub(r"\s+", "", text)) <= SHORT_TEXT_THRESHOLD:
        return True

    return False
