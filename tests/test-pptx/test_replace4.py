from pathlib import Path
from typing import List, Tuple
from pptx import Presentation
from tqdm import tqdm

from machtrans.pptx.extract import get_paragraph_itr
from machtrans.pptx.replace import replace


def main():
    in_path = Path("data-bin/2025-0813/机械基础.pptx")
    out_path = Path("data-bin/2025-0813/机械基础_edited4.pptx")

    prs = Presentation(in_path)

    ppt_itr_in = list(get_paragraph_itr(prs, False))

    bar = tqdm(ppt_itr_in, total=len(ppt_itr_in), desc="Replacing", leave=False)
    for si, shpi, pi, p_in in bar:
        new_text = (p_in.text or "") + "喵"  # 你的替换逻辑
        replace(p_in, new_text, keep_whitespace=True)

    prs.save(out_path)
    print(f"完成：{out_path}")


if __name__ == "__main__":
    main()
