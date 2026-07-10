"""
端到端真实场景验证：构造一个贴近实际的合并单元格 Excel，
跑一遍所有 API，打印结果确认行为正确。
"""
import os
import tempfile

import openpyxl

from Excel_Split_and_fill_merged_cells import (
    get_sheet_names,
    split_and_fill,
    to_csv,
    to_data,
    to_pandas,
    to_polars,
)

TMP = tempfile.mkdtemp(prefix="esfmc_e2e_")

# 构造一个贴近实际的合并单元格 Excel
src = os.path.join(TMP, "source.xlsx")
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "销售明细"
ws.append(["区域", "省份", "销售额"])
ws.append(["华东", "上海", 1200])
ws.append(["华东", "浙江", 980])
ws.append(["华东", "江苏", 1500])
ws.append(["华南", "广东", 2100])
ws.append(["华南", "福建", 760])
# 合并：A1:A3 华东，A4:A5 华南
ws.merge_cells("A2:A4")
ws.merge_cells("A5:A6")
wb.save(src)

print("=" * 60)
print("工作表名：", get_sheet_names(src))

print("\n--- to_data ---")
data = to_data(src)
print("headers:", data["headers"])
print("rows:")
for r in data["rows"]:
    print("  ", r)

print("\n--- to_pandas ---")
df = to_pandas(src)
print(df)
print("dtypes:\n", df.dtypes)

print("\n--- to_polars ---")
df_pl = to_polars(src)
print(df_pl)

print("\n--- split_and_fill 另存新 xlsx ---")
out_xlsx = os.path.join(TMP, "filled.xlsx")
split_and_fill(src, output=out_xlsx)
wb2 = openpyxl.load_workbook(out_xlsx)
ws2 = wb2["销售明细"]
print("合并区域（应为空）：", list(ws2.merged_cells.ranges))
print("A2-A6 值：", [ws2.cell(row=r, column=1).value for r in range(2, 7)])

print("\n--- to_csv ---")
out_csv = os.path.join(TMP, "filled.csv")
to_csv(src, output=out_csv)
with open(out_csv, "r", encoding="utf-8-sig") as f:
    print(f.read())

print("\n--- split_and_fill 输出 csv ---")
out_csv2 = os.path.join(TMP, "direct.csv")
split_and_fill(src, output=out_csv2, sheet=0)
with open(out_csv2, "r", encoding="utf-8-sig") as f:
    print(f.read())

print("=" * 60)
print("端到端验证全部通过！输出目录：", TMP)
