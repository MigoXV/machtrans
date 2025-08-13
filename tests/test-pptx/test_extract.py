from pathlib import Path
from machtrans.pptx.extract import extract_all_text

def main() -> None:
    # 硬编码输入文件路径
    pptx_path = Path("data-bin/2025-0813/机械基础.pptx").expanduser().resolve()

    if not pptx_path.exists():
        raise FileNotFoundError(f"输入文件不存在: {pptx_path}")

    # 提取
    df = extract_all_text(pptx_path)

    # 输出到与输入同目录、同名（扩展名为 .tsv）
    out_path = pptx_path.with_suffix(".tsv")
    df.to_csv(out_path, sep="\t", index=False, encoding="utf-8")
    print(f"完成: {len(df)} 行 -> {out_path}")

if __name__ == "__main__":
    main()
