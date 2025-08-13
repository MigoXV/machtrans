from machtrans.pptx.extract import get_paragraph_itr
from pathlib import Path
from pptx import Presentation

def replace(prs:Presentation,si:int,shpi:int,pi:int,text:str):
    prs.slides[si].shapes[shpi].text_frame.paragraphs[pi].text = text

def main():
    input_prs = Presentation(Path("data-bin/2025-0813/机械基础.pptx"))
    output_prs = Presentation(Path("data-bin/2025-0813/机械基础.pptx"))
    ppt_itr = get_paragraph_itr(input_prs)    
    for (si, shpi, pi, p) in ppt_itr:
        # print(p)
        text = p.text + "喵"
        replace(output_prs, si, shpi, pi, text)
    # 保存
    output_prs.save("data-bin/2025-0813/机械基础_edited.pptx")

if __name__ == "__main__":
    main()
