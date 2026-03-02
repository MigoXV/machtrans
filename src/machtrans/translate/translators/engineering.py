import asyncio
import json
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
        summary_model: str | None = None,
        concurrency: int = 20,
        client: openai.AsyncOpenAI | None = None,
    ):
        self.client = client or openai.AsyncOpenAI(api_key=api_key, base_url=base_url)
        self.model = model                        # 翻译模型
        self.source_lang = source_lang            # 源语言
        self.target_lang = target_lang            # 目标语言
        self.summary_model = summary_model or model  # 上下文摘要模型
        self.concurrency = concurrency            # 最大并发翻译数
        self.dynamic_rules: dict[str, str] = {}  # 本次翻译会话的动态术语规则

    async def translate(
        self,
        text_itr: AsyncIterable[str],
        *,
        context_prompt: str | None = None,      # 预生成的上下文提示，None 时自动生成
        context_text_itr: AsyncIterable[str] | None = None,  # 用于生成上下文的文本源
        source_name: str = "",
        section_name: str = "",
    ) -> list[str]:  # 返回与输入等长的中文译文列表
        texts = [text async for text in text_itr]
        if not texts:
            return []

        # 将普通列表包装为异步迭代器
        async def _list_to_aiter(items: list[str]) -> AsyncIterable[str]:
            for item in items:
                yield item

        # 若未提供上下文，则自动从文本中生成
        if context_prompt is None:
            ctx_source: AsyncIterable[str] = (
                context_text_itr
                if context_text_itr is not None
                else _list_to_aiter(texts)
            )
            context_prompt, dynamic_rules = await self.build_translation_context(
                ctx_source,
                source_name=source_name,
                section_name=section_name,
            )
        else:
            dynamic_rules = {}

        # 更新动态术语规则
        self.dynamic_rules.clear()
        self.dynamic_rules.update(dynamic_rules)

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
                    inflight = asyncio.create_task(self.translate_one(text, context_prompt))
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

    # 构建翻译 system 指令，可附加上下文提示
    def _build_translate_instructions(self, context_prompt: str) -> str:
        return prompts.translate_instructions(
            context_prompt,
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

    # 查询动态术语规则（本次会话从上下文提取）
    def _match_dynamic_translation(self, text: str) -> str | None:
        normalized = text.strip().lower()
        if not normalized:
            return None
        return self.dynamic_rules.get(normalized)

    # 优先匹配强制规则，其次匹配动态规则
    def _match_translation_rule(self, text: str) -> str | None:
        return self.match_forced_translation(text) or self._match_dynamic_translation(text)

    # 将文本行按字符数上限切分为多个块，避免超出模型上下文
    @staticmethod
    def _chunk_lines(lines: list[str], max_chars: int = 12000) -> list[str]:
        chunks: list[str] = []
        current: list[str] = []
        current_len = 0

        for line in lines:
            line_len = len(line) + 1
            if current and current_len + line_len > max_chars:
                chunks.append("\n".join(current))
                current = []
                current_len = 0
            current.append(line)
            current_len += line_len

        if current:
            chunks.append("\n".join(current))

        return chunks

    # 严格解析模型返回的 JSON，提取 context_prompt 与 dynamic_rules
    @staticmethod
    def _parse_context_and_dynamic_rules_strict(
        payload_text: str,
    ) -> tuple[str, dict[str, str]]:
        data = json.loads(payload_text)
        if not isinstance(data, dict):
            raise ValueError("上下文合并输出必须是 JSON object")

        if "context_prompt" not in data or "dynamic_rules" not in data:
            raise ValueError("JSON 必须包含 context_prompt 和 dynamic_rules 字段")

        context_prompt = data["context_prompt"]
        raw_rules = data["dynamic_rules"]

        if not isinstance(context_prompt, str) or not context_prompt.strip():
            raise ValueError("context_prompt 必须是非空字符串")
        if not isinstance(raw_rules, list):
            raise ValueError("dynamic_rules 必须是数组")

        dynamic_rules: dict[str, str] = {}
        for i, item in enumerate(raw_rules, start=1):
            if not isinstance(item, dict):
                raise ValueError(f"dynamic_rules[{i}] 必须是对象")
            if "source" not in item or "target" not in item:
                raise ValueError(f"dynamic_rules[{i}] 必须包含 source/target")
            src = item["source"]
            dst = item["target"]
            if not isinstance(src, str) or not isinstance(dst, str):
                raise ValueError(f"dynamic_rules[{i}] 的 source/target 必须是字符串")
            key = src.strip().lower()
            val = dst.strip()
            if not key or not val:
                raise ValueError(f"dynamic_rules[{i}] 的 source/target 不能为空")
            dynamic_rules[key] = val

        return context_prompt.strip(), dynamic_rules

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

    # 调用流式 API，实时打印增量文本，并在完成后返回完整结果
    async def _stream_response_text_or_raise(
        self, *, header: str, err_msg: str, **response_kwargs: Any
    ) -> str:
        model = response_kwargs["model"]
        instructions = response_kwargs.get("instructions", "") or ""
        user_input = response_kwargs.get("input", "") or ""

        stream = await self.client.chat.completions.create(
            model=model,
            messages=[
                {"role": "system", "content": instructions},
                {"role": "user", "content": user_input},
            ],
            stream=True,
        )

        print(header, flush=True)
        parts: list[str] = []
        async for chunk in stream:
            choices = getattr(chunk, "choices", None) or []
            if not choices:
                continue
            delta = getattr(choices[0], "delta", None)
            delta_text = getattr(delta, "content", None) if delta else None
            if delta_text:
                parts.append(delta_text)
                print(delta_text, end="", flush=True)

        print("", flush=True)
        text = "".join(parts).strip()
        if not text:
            raise RuntimeError(err_msg)
        return text

    # 翻译单条文本：依次检查强制规则、单位判断，再调用模型
    async def translate_one(self, text: str, context_prompt: str = "") -> str:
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
                    "content": self._build_translate_instructions(context_prompt),
                },
                {"role": "user", "content": text},
            ],
        )
        translated = await self._response_text_or_raise(response, "翻译失败：模型未返回可用文本")
        # 若模型原样返回，视为无需翻译
        if self._normalize_for_compare(translated) == self._normalize_for_compare(text):
            return text
        return self._format_bilingual_output(text, translated)

    # 从文本迭代器中提炼翻译上下文和动态术语规则，供后续批量翻译使用
    async def build_translation_context(
        self,
        text_itr: AsyncIterable[str],
        *,
        source_name: str = "",
        section_name: str = "",
    ) -> tuple[str, dict[str, str]]:
        lines = [str(text).strip() async for text in text_itr if str(text).strip()]
        if not lines:
            return "", {}

        # 按块逐一生成摘要，最后合并为统一上下文
        chunks = self._chunk_lines(lines, max_chars=12000)
        tqdm.write(
            f"开始生成翻译上下文：来源={source_name or '(unknown)'}，section={section_name or '(unknown)'}，"
            f"文本条目={len(lines)}，摘要分块={len(chunks)}"
        )

        chunk_summaries: list[str] = []
        for idx, chunk in enumerate(chunks, start=1):
            chunk_summary = await self._stream_response_text_or_raise(
                header=f"\n[上下文摘要 {idx}/{len(chunks)}]",
                err_msg=f"上下文总结失败：第 {idx} 块未返回文本",
                model=self.summary_model,
                instructions=prompts.chunk_summary_instructions(
                    source_lang=self.source_lang,
                    target_lang=self.target_lang,
                ),
                input=prompts.chunk_summary_input(source_name, section_name, idx, len(chunks), chunk),
                text={"format": {"type": "text"}},
            )
            chunk_summaries.append(chunk_summary)

        merge_input_text = prompts.merge_input(source_name, section_name, chunk_summaries)
        merge_instrs = prompts.merge_instructions(
            source_lang=self.source_lang,
            target_lang=self.target_lang,
        )

        # 最多重试 3 次，确保模型输出合法 JSON
        final_context = ""
        dynamic_rules: dict[str, str] = {}
        for attempt in range(1, 4):
            final_payload = await self._stream_response_text_or_raise(
                header=f"\n[上下文摘要合并 尝试 {attempt}/3]",
                err_msg="上下文合并失败：未返回文本",
                model=self.summary_model,
                instructions=merge_instrs,
                input=merge_input_text,
                text={"format": {"type": "text"}},
            )
            try:
                final_context, dynamic_rules = self._parse_context_and_dynamic_rules_strict(
                    final_payload
                )
                break
            except Exception as exc:
                tqdm.write(f"上下文合并 JSON 解析失败（第 {attempt}/3 次）: {exc}")
                if attempt == 3:
                    raise RuntimeError(
                        "上下文合并失败：模型未按要求输出可 json.loads 的严格 JSON"
                    ) from exc

        tqdm.write("翻译上下文总结完成")
        if dynamic_rules:
            preview = ", ".join(f"{k}->{v}" for k, v in list(dynamic_rules.items())[:10])
            tqdm.write(f"动态术语规则 {len(dynamic_rules)} 条: {preview}")
        else:
            tqdm.write("动态术语规则 0 条")
        return final_context, dynamic_rules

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
