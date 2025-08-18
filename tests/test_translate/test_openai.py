from __future__ import annotations

import asyncio
import os
from pathlib import Path
from typing import Any, List, Tuple

from openai import AsyncOpenAI
from pptx import Presentation
from tqdm import tqdm

from machtrans.pptx.extract import get_paragraph_itr
from machtrans.pptx.replace import replace

# 单线程 + 异步并发版本
# 说明：
# - 不再使用线程池；改为 asyncio 并发请求，python-pptx 的写操作仍保持在主线程顺序执行。
# - 仍保留批处理，以控制并发压力与内存占用。
# - 遵循你的偏好：Pathlib、无 argparse、功能集中到函数里，最后用 if __name__ == "__main__" 调用。




# ===== 可调参数（用环境变量覆盖）=====
TARGET_LANG = os.getenv("TRANSLATE_TARGET_LANG", "fr")  # 目标语言：fr / en / de / ...
MODEL = os.getenv(
    "OPENAI_TRANSLATE_MODEL", "THUDM/glm-4-9b-chat"
)  # 模型名（你的账号可用的就行）
BATCH_SIZE = int(os.getenv("TRANSLATE_BATCH_SIZE", "32"))  # 每批处理的段落数
MAX_RETRIES = int(os.getenv("TRANSLATE_MAX_RETRIES", "5"))  # 每条失败重试次数
RETRY_BASE_DELAY = float(os.getenv("TRANSLATE_RETRY_BASE_DELAY", "10"))  # 初始退避秒数
# 单线程异步并发限制（同时起飞的请求数）；若要更猛可适当调大
MAX_CONCURRENCY = int(os.getenv("TRANSLATE_MAX_CONCURRENCY", "32"))

# ===== OpenAI 兼容服务配置 =====
OPENAI_BASE_URL = os.getenv("OPENAI_BASE_URL", "https://api.siliconflow.cn/v1")
OPENAI_API_KEY = os.getenv("OPENAI_API_KEY", "")  # 建议用环境变量传入


def _lang_name(code: str) -> str:
    # 仅用于提示文本；未知时 fallback 给 code
    return {
        "fr": "French",
        "en": "English",
        "de": "German",
        "es": "Spanish",
        "ja": "Japanese",
        "ko": "Korean",
        "ru": "Russian",
        "it": "Italian",
        "pt": "Portuguese",
        "zh": "Chinese",
    }.get(code.lower(), code)


async def translate_one_async(
    client: AsyncOpenAI, text: str, sem: asyncio.Semaphore
) -> str:
    # 空文本直接返回
    if not text:
        return ""

    last_err: Exception | None = None

    # 用信号量限制并发，保证“单线程异步 + 控制起飞数”
    async with sem:
        for i in range(MAX_RETRIES):
            try:
                # 优先用 Chat Completions（覆盖率高）
                try:
                    resp = await client.chat.completions.create(
                        model=MODEL,
                        temperature=0.2,
                        messages=[
                            {
                                "role": "system",
                                "content": (
                                    "You are a precise technical translator. "
                                    f"Translate the user's Chinese text into {_lang_name(TARGET_LANG)} only. "
                                    "Keep original line breaks/spacing; preserve numbers, units, symbols; "
                                    "keep LaTeX ($...$, $$...$$) and placeholders like {x} unchanged. "
                                    "Do not add quotes or explanations. If already in target language, return as-is."
                                ),
                            },
                            {"role": "user", "content": text},
                        ],
                    )
                    out = resp.choices[0].message.content or ""
                    return out.strip("\n")
                except AttributeError:
                    # 新 responses API 兜底
                    resp = await client.responses.create(
                        model=MODEL,
                        input=[
                            {
                                "role": "system",
                                "content": (
                                    "You are a precise technical translator. "
                                    f"Translate the user's Chinese text into {_lang_name(TARGET_LANG)} only. "
                                    "Keep original line breaks/spacing; preserve numbers, units, symbols; "
                                    "keep LaTeX ($...$, $$...$$) and placeholders like {x} unchanged. "
                                    "Do not add quotes or explanations. If already in target language, return as-is."
                                ),
                            },
                            {"role": "user", "content": text},
                        ],
                    )
                    out = getattr(resp, "output_text", None)
                    if not out and getattr(resp, "output", None):
                        chunks: List[str] = []
                        for item in resp.output:  # type: ignore[attr-defined]
                            if hasattr(item, "content") and item.content:
                                for c in item.content:
                                    if getattr(c, "type", None) == "output_text":
                                        chunks.append(getattr(c, "text", ""))
                        out = "".join(chunks)
                    return (out or "").strip("\n")

            except Exception as e:  # 网络抖动/限流等
                last_err = e
                tqdm.write(
                    f"[Error] Attempt {i+1}/{MAX_RETRIES} for text: {text[:50]!r} -> {e}"
                )
                delay = RETRY_BASE_DELAY * (2**i)
                await asyncio.sleep(delay)

    # 全部失败：回退原文，至少不中断流程
    tqdm.write(
        f"[Fail] All retries exhausted for text: {text[:50]!r} | Last error: {last_err}"
    )
    return text


def batched(seq, n: int):
    # 简单分批迭代器
    buf: list[Any] = []
    for x in seq:
        buf.append(x)
        if len(buf) >= n:
            yield buf
            buf = []
    if buf:
        yield buf


async def translate_ppt_async(in_path: Path, out_path: Path):
    # 读取 PPT
    prs = Presentation(in_path)

    # False: 不过滤“空段/占位”，与现有实现对齐（如需可改）
    items: List[Tuple[int, int, int, object]] = list(get_paragraph_itr(prs, False))

    # 单 Async 客户端；底层用一个事件循环，无多线程
    client = AsyncOpenAI(base_url=OPENAI_BASE_URL, api_key=OPENAI_API_KEY)

    # 信号量限制并发
    sem = asyncio.Semaphore(MAX_CONCURRENCY)

    bar = tqdm(total=len(items), desc="Translating & Replacing (async)", leave=False)

    # 逐批处理，控制内存占用与速率；翻译并发，写回顺序
    for batch in batched(items, BATCH_SIZE):
        texts = [(p.text or "") for (_, _, _, p) in batch]

        # 并发发起翻译请求
        tasks = [translate_one_async(client, t, sem) for t in texts]
        results = await asyncio.gather(*tasks)

        # 顺序写回；保持与段落一一对应
        for (si, shpi, pi, p_in), new_text in zip(batch, results):
            input_text = p_in.text.strip()
            if not input_text:
                continue
            tqdm.write(f"old | {p_in.text} | new | {new_text}")
            replace(p_in, new_text, keep_whitespace=True)  # 只替换文本，不动格式
            bar.update(1)

    # 保存输出
    prs.save(out_path)
    bar.close()


def translate_single_pptx(in_path: Path, out_path: Path):
    # I/O 路径（可改）
    # in_path = Path("data-bin/2025-0813/机械基础.pptx")
    # out_path = Path("data-bin/2025-0813/机械基础_edited_async.pptx")

    # 环境健壮性检查：提醒未配置 API KEY
    if not OPENAI_API_KEY:
        tqdm.write("[Warn] OPENAI_API_KEY 为空，请通过环境变量配置 API Key！")

    # 跑异步主流程
    asyncio.run(translate_ppt_async(in_path, out_path))
    print(f"完成：{out_path}")


async def translate_single_pptx_async(
    client: AsyncOpenAI, in_path: Path, out_path: Path
):
    prs = Presentation(in_path)
    items = list(get_paragraph_itr(prs, False))
    sem = asyncio.Semaphore(MAX_CONCURRENCY)
    bar = tqdm(total=len(items), desc=f"{in_path.name}", leave=False)

    for batch in batched(items, BATCH_SIZE):
        texts = [(p.text or "") for (_, _, _, p) in batch]
        tasks = [translate_one_async(client, t, sem) for t in texts]
        results = await asyncio.gather(*tasks)
        for (si, shpi, pi, p_in), new_text in zip(batch, results):
            input_text = (p_in.text or "").strip()
            if not input_text:
                continue
            tqdm.write(f"old | {p_in.text} | new | {new_text}")
            replace(p_in, new_text, keep_whitespace=True)
            bar.update(1)
    prs.save(out_path)
    bar.close()


async def translate_dir_async(input_dir: Path, output_dir: Path):
    output_dir.mkdir(parents=True, exist_ok=True)
    pptx_files = sorted(input_dir.glob("*.pptx"))
    async with AsyncOpenAI(base_url=OPENAI_BASE_URL, api_key=OPENAI_API_KEY) as client:
        for pptx_file in tqdm(pptx_files, desc="Translating PPTX files", leave=False):
            out_path = output_dir / pptx_file.name
            await translate_single_pptx_async(client, pptx_file, out_path)


def translate_dir(input_dir: Path, output_dir: Path):
    if not OPENAI_API_KEY:
        tqdm.write("[Warn] OPENAI_API_KEY 为空，请通过环境变量配置 API Key！")
    asyncio.run(translate_dir_async(input_dir, output_dir))


if __name__ == "__main__":
    # translate_single_pptx()
    input_dir = Path("data-bin/2025-0818/cn")
    output_dir = Path("data-bin/2025-0818/fr")
    translate_dir(input_dir, output_dir)
