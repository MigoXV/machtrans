from openpyxl import load_workbook
import os

print("input file:", os.getenv("INPUT_FILE"))
print("sheet name:", os.getenv("SHEET_NAME"))

wb = load_workbook(os.getenv("INPUT_FILE"), data_only=False)
ws = wb[os.getenv("SHEET_NAME")]


def translate(text: str) -> str:
    # 替换为你的翻译逻辑
    return text + "\n\n" + text + "_translated"


for row in ws.iter_rows():
    for cell in row:
        value = cell.value

        # 跳过空值
        if value is None:
            continue

        # 只处理字符串
        if not isinstance(value, str):
            continue

        # 跳过公式
        if value.startswith("="):
            continue

        # 只翻译合并单元格左上角（安全做法）
        if cell.coordinate in ws.merged_cells:
            # 只在左上角才有值，其它本身是None
            pass

        cell.value = translate(value)

wb.save("output.xlsx")
