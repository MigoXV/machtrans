from pathlib import Path
from typing import List, Tuple
from pptx import Presentation
from pptx.dml.color import RGBColor
from tqdm import tqdm

from machtrans.pptx.extract import get_paragraph_itr


def _copy_run_style(src_run, dst_run) -> None:
    # 尽量复制常见字体样式
    s = src_run.font
    d = dst_run.font
    d.bold = s.bold
    d.italic = s.italic
    d.underline = s.underline
    d.size = s.size
    d.name = s.name
    try:
        if s.color and s.color.rgb:
            d.color.rgb = RGBColor(*(s.color.rgb))
    except Exception:
        pass


def set_paragraph_text_preserve_runs(p, new_text: str, keep_whitespace: bool = True) -> None:
    """
    将整段 new_text 写回段落 p，尽量保留原 runs 的数量与样式：
    - 不直接赋值 p.text（会丢失 runs）
    - 按原各 run 文本长度比例切分译文，逐个 run 赋值
    - 若译文更短，多余的 runs 清空文本；若更长，最后一个 run 多分一点
    """
    old_runs = list(p.runs)
    if not old_runs:
        # 段落里没有 run，则新建一个
        r = p.add_run()
        r.text = new_text
        return

    # 原各 run 的“长度权重”
    def eff_len(s: str) -> int:
        return len(s) if keep_whitespace else sum(1 for ch in s if not ch.isspace())

    lens = [eff_len(r.text or "") for r in old_runs]
    total = sum(lens)

    # 回退：如果原始总长度为 0，则把译文全写进第一个 run，其余 run 清空
    if total == 0:
        old_runs[0].text = new_text
        for r in old_runs[1:]:
            r.text = ""
        return

    N = len(new_text)
    # 计算每个 run 应分到的长度（最后一个 run 吃误差）
    alloc: List[int] = []
    acc = 0
    for i, L in enumerate(lens):
        if i < len(lens) - 1:
            n = round(N * (L / total))
            alloc.append(n)
            acc += n
        else:
            alloc.append(N - acc)

    # 切分译文
    pieces: List[str] = []
    cur = 0
    for n in alloc:
        pieces.append(new_text[cur : cur + max(0, n)])
        cur += max(0, n)

    # 逐 run 写回文本，保留样式
    for r, piece in zip(old_runs, pieces):
        if keep_whitespace:
            r.text = piece
        else:
            # 仅替换“非空白”对应长度，空白尽量保持（可按需调整）
            src = r.text or ""
            out_chars = []
            it = iter(piece)
            for ch in src:
                if ch.isspace():
                    out_chars.append(ch)
                else:
                    out_chars.append(next(it, ""))  # 用 piece 中的字符填充
            r.text = "".join(out_chars)

    # 若译文比预期更长（极少见），在最后一个 run 追加剩余
    if cur < len(new_text):
        old_runs[-1].text = old_runs[-1].text + new_text[cur:]


def replace_preserving_format(prs: Presentation, si: int, shpi: int, pi: int, text: str) -> None:
    """
    用保留 runs 格式的方式替换指定段落文本
    注意：如果你的 get_paragraph_itr 能保证 (si, shpi, pi) 与 output 的结构一一对应，这样索引即可；
    否则更稳妥的是“同时遍历 input/output 并行 zip”。
    """
    p = prs.slides[si].shapes[shpi].text_frame.paragraphs[pi]
    set_paragraph_text_preserve_runs(p, text, keep_whitespace=True)


def main():
    in_path = Path("data-bin/2025-0813/机械基础.pptx")
    out_path = Path("data-bin/2025-0813/机械基础_edited3.pptx")

    input_prs = Presentation(in_path)
    output_prs = Presentation(in_path)  # 单纯再加载一次，得到独立副本

    ppt_itr_in = list(get_paragraph_itr(input_prs))
    ppt_itr_out = list(get_paragraph_itr(output_prs))

    assert len(ppt_itr_in) == len(ppt_itr_out), "输入/输出段落数不一致，考虑并行遍历而非用索引"

    bar = tqdm(zip(ppt_itr_in, ppt_itr_out), total=len(ppt_itr_in), desc="Replacing", leave=False)
    for (si, shpi, pi, p_in), (_, _, _, p_out) in bar:
        new_text = (p_in.text or "") + "喵"  # 你的替换逻辑
        set_paragraph_text_preserve_runs(p_out, new_text, keep_whitespace=True)

    output_prs.save(out_path)
    print(f"完成：{out_path}")


if __name__ == "__main__":
    main()
