# 本模块集中存放 EngineeringTranslator 使用的所有提示词模板


def translate_instructions(
    context_prompt: str = "",
    *,
    source_lang: str = "法语",
    target_lang: str = "简体中文",
) -> str:
    """
    翻译 system 指令。
    若提供了上下文摘要，则拼接到基础指令后面供模型参考。
    """
    base = (
        f"你是专业翻译。将用户提供的{source_lang}文本翻译成{target_lang}。"
        f"只输出{target_lang}译文，不要解释，不要加引号，不要重复原文。"
        "尽量保留原有语气、格式、换行。"
        "如果单元格只有一个词、缩写或短语，请结合提供的文档上下文选择最贴切译法，"
        "并在全文中保持术语一致。"
        "如果你认为没有必要翻译（例如已经是常用术语、单位、代码等），可以直接返回原文。"
    )
    if not context_prompt:
        return base
    return f"{base}\n\n以下是基于文件名与全文提炼的翻译上下文（优先参考）：\n{context_prompt}"


def chunk_summary_instructions(
    *, source_lang: str = "法语", target_lang: str = "中文"
) -> str:
    """
    分块摘要生成指令：引导模型从文本片段中提炼上下文摘要。
    """
    return (
        f"你在为{source_lang}->{target_lang}批量翻译构建上下文。"
        f"请根据给定来源信息与文本片段，输出简洁{target_lang}总结，帮助后续翻译单词/短语。"
        f"重点输出：1) 文本主题/场景 2) 常见术语及推荐译法（{source_lang}->{target_lang}）"
        "3) 缩写/专有名词处理建议 4) 翻译风格（正式/技术/营销等）。"
        "不要复述全部原文，控制在400字以内。"
    )


def chunk_summary_input(
    source_name: str,
    section_name: str,
    idx: int,
    total: int,
    chunk: str,
) -> str:
    """
    分块摘要的用户输入：标注来源、分组和片段进度，附带当前块的文本。
    """
    return (
        f"来源: {source_name}\n"
        f"分组: {section_name}\n"
        f"片段进度: {idx}/{total}\n\n"
        "以下是待翻译文本片段：\n"
        f"{chunk}"
    )


def merge_instructions(*, source_lang: str = "法语", target_lang: str = "中文") -> str:
    """
    合并摘要指令：要求模型将多个分块摘要合并为严格 JSON 输出。
    """
    return (
        f"你在合并多个（或单个）翻译上下文摘要，用于指导后续{source_lang}->{target_lang}逐条翻译。"
        "必须只输出合法 JSON，不能输出 markdown、代码块、解释、前后缀文本。"
        "输出必须能被 Python json.loads 直接解析。"
        f'固定结构：{{"context_prompt":"...","dynamic_rules":[{{"source":"{source_lang}","target":"{target_lang}"}}]}}。'
        "其中 context_prompt 为简洁可执行的翻译指导（主题/风格/判定原则）；"
        "dynamic_rules 为常见术语/缩写/短语的推荐译法（优先 10-30 项）。"
        "如果术语不足，也必须返回空数组。"
    )


def merge_input(
    source_name: str,
    section_name: str,
    chunk_summaries: list[str],
) -> str:
    """
    合并摘要的用户输入：将所有分块摘要拼接后交给模型合并去重。
    """
    summaries_text = "\n\n".join(
        f"## 摘要{i}\n{summary}"
        for i, summary in enumerate(chunk_summaries, start=1)
    )
    return (
        f"来源: {source_name}\n"
        f"分组: {section_name}\n\n"
        f"以下是分块摘要，请合并去重：\n\n{summaries_text}"
    )
