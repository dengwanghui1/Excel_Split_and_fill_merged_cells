"""
Excel_Split_and_fill_merged_cells
=================================

只要输入 Excel 文件路径，就能自动识别合并单元格、拆分并填入对应内容。

支持的处理结果：
- 覆盖原文件
- 另存为新的 Excel 文件
- 另存为 CSV
- 输出 pandas / polars DataFrame
- 输出原生 dict（headers + rows）

快速示例：
    >>> from Excel_Split_and_fill_merged_cells import split_and_fill, to_pandas

    # 拆分并覆盖原文件
    >>> split_and_fill("data.xlsx")

    # 另存为新 Excel
    >>> split_and_fill("data.xlsx", output="clean.xlsx")

    # 另存为 CSV
    >>> from Excel_Split_and_fill_merged_cells import to_csv
    >>> to_csv("data.xlsx", output="out.csv")

    # 直接拿到 pandas DataFrame
    >>> df = to_pandas("data.xlsx")

    # 直接拿到 polars DataFrame
    >>> from Excel_Split_and_fill_merged_cells import to_polars
    >>> df = to_polars("data.xlsx")
"""

from .core import (
    split_and_fill,
    to_csv,
    to_pandas,
    to_polars,
    to_data,
    get_sheet_names,
    process,
)

__version__ = "0.1.0"
__author__ = "辉哥 & 旺财"
__email__ = ""
__license__ = "MIT"

__all__ = [
    "split_and_fill",
    "process",
    "to_csv",
    "to_pandas",
    "to_polars",
    "to_data",
    "get_sheet_names",
    "__version__",
]
