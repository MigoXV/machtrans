from pathlib import Path
from typing import List, Tuple

from pptx import Presentation
from tqdm import tqdm
from vllm import LLM, SamplingParams
from vllm.sampling_params import BeamSearchParams

from machtrans.pptx.extract import get_paragraph_itr
from machtrans.pptx.replace import replace


def run_beam(llm: LLM, prompts: list[str]) -> list[str]:
    # Beam Search 解码（需要 llm.beam_search）
    params = BeamSearchParams(beam_width=4, max_tokens=512)
    outs = llm.beam_search(prompts, params)
    return [o.outputs[0].text.strip() for o in outs]


class Translator:
    def __init__(self):
        model_id = "model-bin/models--ByteDance-Seed--Seed-X-PPO-7B/snapshots/6ef78fc034ec86c0036d7a7ca2bfc24607f48050"
        # self.llm = LLM(
        #     model=model_id,
        #     tensor_parallel_size=1,
        #     gpu_memory_utilization=0.92,
        #     enable_prefix_caching=True,
        # )
        self.llm = LLM(
            model=model_id,
            max_num_seqs=512,
            tensor_parallel_size=1,
            enable_prefix_caching=True,
            gpu_memory_utilization=0.92,
            task="generate"
        )
        # Beam Search（官方推荐）
        self.beam_params = BeamSearchParams(
            beam_width=4,
            max_tokens=512,  # 不要给到 512，短句用小一点，避免越界扩写
        )
        # 备用：采样参数（需要时再用）
        self.sampling_params = SamplingParams(
            temperature=0.3,  # 不再用绝对贪心
            max_tokens=128,
            repetition_penalty=1.05,  # 轻微抑制复读
            frequency_penalty=0.2,
            presence_penalty=0.0,
            stop=["\n\n", "<br>"],  # 避免生成 HTML 换行
            skip_special_tokens=True,
        )

    def translate(self, prompts: List[str]) -> List[str]:
        outs = self.llm.generate(prompts, self.sampling_params,use_tqdm=False)
        return [o.outputs[0].text.strip() for o in outs]


def get_prompt(raw_text: str):
    return f"""
Translate the following Chinese sentence into French
{raw_text}<fr>
"""


def main():
    in_path = Path("data-bin/2025-0813/机械基础.pptx")
    out_path = Path("data-bin/2025-0813/机械基础_edited4.pptx")

    prs = Presentation(in_path)
    translator = Translator()
    ppt_itr_in = list(get_paragraph_itr(prs, False))

    bar = tqdm(ppt_itr_in, total=len(ppt_itr_in), desc="Replacing", leave=False)
    for si, shpi, pi, p_in in bar:
        text = p_in.text.replace(" ","")
        # text = "动力部分："
        if len(text) > 0:
            new_text = translator.translate([get_prompt(text)])[0]
            new_text = new_text.replace("<br>", "").strip()
            tqdm.write(f"old | {text} | new | {new_text}")
            # replace(p_in, new_text, keep_whitespace=True)

    prs.save(out_path)
    print(f"完成：{out_path}")


if __name__ == "__main__":
    main()
