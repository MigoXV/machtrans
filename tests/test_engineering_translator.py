from __future__ import annotations

import asyncio
from collections.abc import AsyncIterable
from types import SimpleNamespace

from machtrans.translate.translators.engineering import EngineeringTranslator


class FakeCompletions:
    def __init__(self) -> None:
        self.calls: list[str] = []

    async def create(self, *, messages, **kwargs):
        user_text = messages[-1]["content"]
        self.calls.append(user_text)
        return SimpleNamespace(
            choices=[
                SimpleNamespace(
                    message=SimpleNamespace(content=f"TR:{user_text}"),
                )
            ]
        )


class FakeClient:
    def __init__(self) -> None:
        self.completions = FakeCompletions()
        self.chat = SimpleNamespace(completions=self.completions)


async def _aiter(items: list[str]) -> AsyncIterable[str]:
    for item in items:
        yield item


def test_translate_keeps_hard_rules_cache_and_order() -> None:
    async def run() -> None:
        client = FakeClient()
        translator = EngineeringTranslator(
            model="fake-model",
            source_lang="法语",
            target_lang="简体中文",
            concurrency=4,
            client=client,
        )

        result = await translator.translate(
            _aiter(["bonjour", "m2", "bonjour", "1A2", "unite"])
        )

        assert result == [
            "bonjour\nTR:bonjour",
            "m2",
            "bonjour\nTR:bonjour",
            "1A2",
            "unite\n单位",
        ]
        assert client.completions.calls == ["bonjour"]

    asyncio.run(run())
