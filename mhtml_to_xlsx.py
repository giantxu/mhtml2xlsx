import re
import html
import sys
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime

if len(sys.argv) > 1:
    INPUT_FILE = sys.argv[1]
    OUTPUT_FILE = os.path.splitext(INPUT_FILE)[0] + ".xlsx"
else:
    INPUT_FILE = "/Users/xuzheng/Documents/621/621-2407-1.MHTML"
    OUTPUT_FILE = "/Users/xuzheng/Documents/621/621-2407-1.xlsx"

print("读取文件...")
with open(INPUT_FILE, "r", encoding="utf-8", errors="replace") as f:
    content = f.read()

# 找到 HTML body 中的 table，跳过 CSS/head 部分
body_start = content.find("<body")
if body_start == -1:
    body_start = content.find("<table")
chunk = content[body_start:]
del content  # 释放内存

print("提取表格行...")

# 用正则提取所有 <tr>...</tr>
tr_pattern = re.compile(r"<tr\b[^>]*>(.*?)</tr>", re.DOTALL | re.IGNORECASE)
td_pattern = re.compile(r"<t[dh]\b[^>]*>(.*?)</t[dh]>", re.DOTALL | re.IGNORECASE)
tag_pattern = re.compile(r"<[^>]+>")

def clean(text):
    text = tag_pattern.sub("", text)
    text = html.unescape(text)
    return text.strip()

rows = []
for tr_match in tr_pattern.finditer(chunk):
    cells = [clean(m.group(1)) for m in td_pattern.finditer(tr_match.group(1))]
    if cells:
        rows.append(cells)

del chunk

print(f"共找到 {len(rows)} 行（含表头）")

if not rows:
    raise ValueError("未找到表格数据")

headers = rows[0]
data_rows = rows[1:]

# 写入 XLSX
print("写入 XLSX...")
wb = Workbook()
ws = wb.active
ws.title = "Sheet1"

thin = Side(style="thin")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
header_font = Font(bold=True, size=10)
header_fill = PatternFill("solid", start_color="DDDDDD")

for col_idx, header in enumerate(headers, 1):
    cell = ws.cell(row=1, column=col_idx, value=header)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = border

TEXT_AS_STRING = {"凭证编号", "总帐科目", "公司代码"}
DATE_COLS = {"过账日期"}
NUMBER_COLS = {"本币金额"}

for row_idx, row in enumerate(data_rows, 2):
    for col_idx, (header, value) in enumerate(zip(headers, row), 1):
        cell = ws.cell(row=row_idx, column=col_idx)
        cell.border = border
        cell.font = Font(size=10)

        if header in TEXT_AS_STRING:
            cell.value = value
            cell.alignment = Alignment(horizontal="left")
        elif header in DATE_COLS:
            try:
                cell.value = datetime.strptime(value, "%Y-%m-%d").date()
                cell.number_format = "YYYY-MM-DD"
                cell.alignment = Alignment(horizontal="center")
            except ValueError:
                cell.value = value
                cell.alignment = Alignment(horizontal="center")
        elif header in NUMBER_COLS:
            try:
                cell.value = float(value.replace(",", ""))
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right")
            except ValueError:
                cell.value = value
                cell.alignment = Alignment(horizontal="right")
        else:
            cell.value = value
            cell.alignment = Alignment(horizontal="center")

ws.freeze_panes = "A2"
ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"

# 列宽（采样前200行）
for col_idx, header in enumerate(headers, 1):
    col_letter = get_column_letter(col_idx)
    max_len = len(header)
    for row_idx in range(2, min(len(data_rows) + 2, 202)):
        val = ws.cell(row=row_idx, column=col_idx).value
        if val is not None:
            max_len = max(max_len, len(str(val)))
    ws.column_dimensions[col_letter].width = min(max_len + 2, 30)

wb.save(OUTPUT_FILE)
print(f"完成：{len(data_rows)} 行数据 → {OUTPUT_FILE}")
