from pathlib import Path
from typing import Any, Iterator, Tuple

import pandas as pd
from pptx import Presentation
from pptx.text.text import _Paragraph
from tqdm import tqdm


def iter_shapes(shapes) -> Iterator[Any]:
    """递归展开分组形状，yield 每个 shape。
    如果形状是分组形状（类型为 6），则递归展开其内部的形状。
    """
    for shp in shapes:
        yield shp
        # 6 == MSO_SHAPE_TYPE.GROUP，避免直接导入常量
        if getattr(shp, "shape_type", None) == 6:
            for inner in iter_shapes(shp.shapes):
                yield inner


def extract_all_text(pptx_path: Path) -> pd.DataFrame:
    """从 PPTX 文件中提取所有文本内容。

    Args:
        pptx_path (Path): PPTX 文件路径。

    Returns:
        pd.DataFrame: 包含所有提取文本的 DataFrame。
    """
    prs = Presentation(pptx_path)
    df = pd.DataFrame(columns=["slide", "shape_id", "para", "level", "text"])
    # 遍历每张幻灯片
    slides_bar = tqdm(prs.slides, desc="Processing Slides", leave=False)
    for si, slide in enumerate(slides_bar):
        # 遍历幻灯片中的所有形状（包括分组形状）
        shape_bar = tqdm(slide.shapes, desc="Processing Shapes", leave=False)
        for shp in iter_shapes(shape_bar):
            if not hasattr(shp, "text_frame"):
                continue
            # 遍历文本框中的段落
            paragraph_bar = tqdm(
                shp.text_frame.paragraphs, desc="Processing Paragraphs", leave=False
            )
            for pi, p in enumerate(paragraph_bar):
                level = p.level or 0
                text = "".join(run.text for run in p.runs)
                if text and text.strip():
                    df.loc[len(df)] = [
                        si,
                        getattr(shp, "shape_id", -1),
                        pi,
                        level,
                        text,
                    ]
    return df


def get_paragraph_itr(
    prs: Presentation, disable_tqdm: bool = True
) -> Iterator[Tuple[int, int, int, _Paragraph]]:
    """从 PPTX 文件中提取所有文本内容。

    Args:
        pptx_path (Path): PPTX 文件路径。

    Returns:
        pd.DataFrame: 包含所有提取文本的 DataFrame。
    """

    df = pd.DataFrame(columns=["slide", "shape_id", "para", "level", "text"])
    # 遍历每张幻灯片
    slides_bar = tqdm(
        prs.slides, desc="Processing Slides", leave=False, disable=disable_tqdm
    )
    for si, slide in enumerate(slides_bar):
        # 遍历幻灯片中的所有形状（包括分组形状）
        shape_bar = tqdm(
            slide.shapes, desc="Processing Shapes", leave=False, disable=disable_tqdm
        )
        for shpi, shp in iter_shapes(enumerate(shape_bar)):
            if not hasattr(shp, "text_frame"):
                continue
            # 遍历文本框中的段落
            paragraph_bar = tqdm(
                shp.text_frame.paragraphs,
                desc="Processing Paragraphs",
                leave=False,
                disable=disable_tqdm,
            )
            for pi, p in enumerate(paragraph_bar):
                yield (si, shpi, pi, p)
