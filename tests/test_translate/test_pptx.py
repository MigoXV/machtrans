from pathlib import Path
from typing import List, Tuple

from pptx import Presentation
from tqdm import tqdm
from vllm import LLM, SamplingParams
from vllm.sampling_params import BeamSearchParams

from machtrans.pptx.extract import get_paragraph_itr
from machtrans.pptx.replace import replace


def run_sampling(llm: LLM, prompts: list[str]) -> list[str]:
    # 纯贪心/采样解码；skip_special_tokens 对 Seed-X 很有用
    params = SamplingParams(temperature=0, max_tokens=512, skip_special_tokens=True)
    outs = llm.generate(prompts, params)
    return [o.outputs[0].text.strip() for o in outs]


def run_beam(llm: LLM, prompts: list[str]) -> list[str]:
    # Beam Search 解码（需要 llm.beam_search）
    params = BeamSearchParams(beam_width=4, max_tokens=512)
    outs = llm.beam_search(prompts, params)
    return [o.outputs[0].text.strip() for o in outs]


class Translator:

    def __init__(self):
        model_id = "model-bin/models--ByteDance-Seed--Seed-X-PPO-7B/snapshots/6ef78fc034ec86c0036d7a7ca2bfc24607f48050"
        self.llm = LLM(
            model=model_id,
            tensor_parallel_size=1,
            gpu_memory_utilization=0.92,
            enable_prefix_caching=True,
        )
        self.sampling_params = SamplingParams(
            temperature=0,
            max_tokens=512,
            skip_special_tokens=True,
        )
        self.beam_params = BeamSearchParams(
            beam_width=4,
            max_tokens=512,
        )

    def run_sampling(self, prompts: List[str]) -> List[str]:
        outs = self.llm.generate(prompts, self.sampling_params, use_tqdm=False)
        results = []
        for out in outs:
            results.append(out.outputs[0].text.strip())
        return results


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
        # text = p_in.text.replace(" ","")
        text = "动力部分："
        if len(text) > 0:
            new_text = translator.run_sampling([get_prompt(text)])[0]
            tqdm.write(f"old | {p_in.text} | new | {new_text}")
            # replace(p_in, new_text, keep_whitespace=True)

    prs.save(out_path)
    print(f"完成：{out_path}")


if __name__ == "__main__":
    main()
