from vllm import LLM, SamplingParams
from vllm.sampling_params import BeamSearchParams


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


def main():
    # 模型可用 repo id 或本地 snapshot 目录
    model_id = "model-bin/models--ByteDance-Seed--Seed-X-PPO-7B/snapshots/6ef78fc034ec86c0036d7a7ca2bfc24607f48050"

    llm = LLM(
        model=model_id,
        tensor_parallel_size=1,  # 多卡就写实际张数
        gpu_memory_utilization=0.92,
        enable_prefix_caching=True,
    )

    prompts = [
        "Translate the following English sentence into Chinese:\nMay the force be with you <zh>",
        "Translate the following English sentence into Chinese and explain it in detail:\nMay the force be with you <zh>",
    ]

    # 任选一种：默认用采样；如需 Beam，把下一行替换为 run_beam
    responses = run_sampling(llm, prompts)
    # responses = run_beam(llm, prompts)

    for i, r in enumerate(responses):
        print(f"[#{i}] {r}")


if __name__ == "__main__":
    main()
