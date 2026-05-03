import asyncio
import re
from collections.abc import AsyncIterable
from typing import Any

import openai
from tqdm import tqdm

from . import prompts

# 不需要翻译的单位集合（直接返回原文）
NO_TRANSLATE_UNIT_CACHE = {
    "m2",
    "m3",
    "ml",
    "m3/km",
    "m3.km",
}
# 不需要翻译的编码格式（如 1A2 之类的代码）
NO_TRANSLATE_CODE_PATTERN = re.compile(r"^\d+[A-Z]\d+$")
# 不需要翻译的「数字 + 空格 + 单个字母」格式（如 5 m、10 t）
NO_TRANSLATE_NUM_UNIT_PATTERN = re.compile(r"^\d+\s[A-Za-z]$")
# 强制翻译规则：固定词汇直接映射（优先级高于模型翻译）
FORCED_TRANSLATION_RULES = {
    "ml": "延米",
    "unite": "单位",
    "forfait": "包干价",
}


# 工程文档专用翻译器（法语 -> 中文），基于 OpenAI Responses API
class EngineeringTranslator:
    def __init__(
        self,
        api_key: str | None = None,
        base_url: str = "https://api.openai.com/v1/",
        *,
        model: str = "gpt-5-nano",
        source_lang: str = "法语",
        target_lang: str = "简体中文",
        concurrency: int = 20,
        client: openai.AsyncOpenAI | None = None,
    ):
        self.client = client or openai.AsyncOpenAI(api_key=api_key, base_url=base_url)
        self.model = model                        # 翻译模型
        self.source_lang = source_lang            # 源语言
        self.target_lang = target_lang            # 目标语言
        self.concurrency = concurrency            # 最大并发翻译数

    async def translate(self, text_itr: AsyncIterable[str]) -> list[str]:  # 返回与输入等长的译文列表
        texts = [text async for text in text_itr]
        if not texts:
            return []

        semaphore = asyncio.Semaphore(self.concurrency)  # 并发限流
        translation_cache: dict[str, str] = {}           # 相同文本的翻译缓存
        inflight_translations: dict[str, asyncio.Task[str]] = {}  # 正在进行的翻译任务
        cache_lock = asyncio.Lock()

        # 带缓存的翻译：相同文本复用结果，并发请求共享同一 Task
        async def _translate_cached(text: str) -> str:
            async with cache_lock:
                cached = translation_cache.get(text)
                if cached is not None:
                    return cached

                inflight = inflight_translations.get(text)
                if inflight is None:
                    inflight = asyncio.create_task(self.translate_one(text))
                    inflight_translations[text] = inflight

            try:
                result = await inflight
            except Exception:
                # 翻译失败时从 inflight 表中移除，允许后续重试
                async with cache_lock:
                    if inflight_translations.get(text) is inflight:
                        inflight_translations.pop(text, None)
                raise

            async with cache_lock:
                translation_cache[text] = result
                if inflight_translations.get(text) is inflight:
                    inflight_translations.pop(text, None)
            return result
        # 保留原始下标，以便按序写回结果        
        async def _translate_index(index: int, text: str) -> tuple[int, str]:
            async with semaphore:
                return index, await _translate_cached(text)

        tasks = [asyncio.create_task(_translate_index(i, text)) for i, text in enumerate(texts)]
        results = [""] * len(texts)        # 按完成顺序收集结果，保持进度条显示        
        for task in tqdm(asyncio.as_completed(tasks), total=len(tasks), desc="翻译中"):
            index, translated = await task
            results[index] = translated
        return results

    # 构建翻译 system 指令
    def _build_translate_instructions(self) -> str:
        return prompts.translate_instructions(
            source_lang=self.source_lang,
            target_lang=self.target_lang,
        )

    # 规范化文本用于比较（折叠空白）
    @staticmethod
    def _normalize_for_compare(text: str) -> str:
        return " ".join(text.strip().split())

    # 输出「原文\n译文」双语格式
    @staticmethod
    def _format_bilingual_output(source_text: str, translated_text: str) -> str:
        return f"{source_text.rstrip()}\n{translated_text}"

    # 查询强制翻译规则
    def _match_translation_rule(self, text: str) -> str | None:
        return self.match_forced_translation(text)

    # 从非流式响应中提取文本，为空则抛出异常
    async def _response_text_or_raise(self, response: Any, err_msg: str) -> str:
        text = ""
        choices = getattr(response, "choices", None) or []
        if choices:
            message = getattr(choices[0], "message", None)
            content = getattr(message, "content", None) if message else None
            if isinstance(content, str):
                text = content
            elif isinstance(content, list):
                parts: list[str] = []
                for item in content:
                    if isinstance(item, dict):
                        if item.get("type") == "text" and item.get("text"):
                            parts.append(str(item["text"]))
                    else:
                        item_type = getattr(item, "type", None)
                        item_text = getattr(item, "text", None)
                        if item_type == "text" and item_text:
                            parts.append(str(item_text))
                text = "".join(parts)
        text = text.strip()
        if not text:
            raise RuntimeError(err_msg)
        return text

    # 翻译单条文本：依次检查强制规则、单位判断，再调用模型
    async def translate_one(self, text: str) -> str:
        if not text.strip():
            return text
        rule_translation = self._match_translation_rule(text)
        if rule_translation is not None:
            return self._format_bilingual_output(text, rule_translation)

        if self.is_common_unit_text(text):
            return text

        response = await self.client.chat.completions.create(
            model=self.model,
            messages=[
                {
                    "role": "system",
                    "content": self._build_translate_instructions(),
                },
                {"role": "user", "content": text},
            ],
        )
        translated = await self._response_text_or_raise(response, "翻译失败：模型未返回可用文本")
        # 若模型原样返回，视为无需翻译
        if self._normalize_for_compare(translated) == self._normalize_for_compare(text):
            return text
        return self._format_bilingual_output(text, translated)

    # 判断文本是否为常见单位或编码（无需翻译）
    @staticmethod
    def is_common_unit_text(text: str) -> bool:
        s = text.strip()
        if not s:
            return False
        if s.lower() in NO_TRANSLATE_UNIT_CACHE:
            return True
        if NO_TRANSLATE_CODE_PATTERN.fullmatch(s):
            return True
        return bool(NO_TRANSLATE_NUM_UNIT_PATTERN.fullmatch(s))

    # 查询强制翻译规则表（FORCED_TRANSLATION_RULES）
    @staticmethod
    def match_forced_translation(text: str) -> str | None:
        normalized = text.strip().lower()
        if not normalized:
            return None
        return FORCED_TRANSLATION_RULES.get(normalized)
