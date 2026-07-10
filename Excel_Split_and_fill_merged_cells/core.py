"""
Excel_Split_and_fill_merged_cells.core
=======================================

核心处理模块：自动识别 Excel 合并单元格，拆分并向每个被合并的
单元格填入原左上角的值。

实现思路（基于 openpyxl + 线程池）：
1. 用 openpyxl 打开工作簿，定位目标工作表。
2. 读取所有合并区域及其左上角值。
3. 调用 unmerge_cells 取消合并。
4. 用线程池并发把左上角值回填到区域内每个单元格
   （openpyxl 对象非线程安全，写操作用锁保护）。
5. 按需输出：覆盖原 xlsx / 另存 xlsx / 另存 CSV /
   返回 pandas / polars DataFrame / 返回原生 dict。
"""

from __future__ import annotations

import csv
import os
import threading
from concurrent.futures import ThreadPoolExecutor
from typing import Any, Dict, List, Optional, Sequence, Union

import openpyxl
from openpyxl.utils import get_column_letter

# 工作表选择类型：索引 / 名称 / 列表 / None(全部)
SheetSelector = Union[int, str, Sequence[Union[int, str]], None]


__all__ = [
    "split_and_fill",
    "to_csv",
    "to_pandas",
    "to_polars",
    "to_data",
    "get_sheet_names",
    "process",  # split_and_fill 的别名，向后兼容
]


# ============================================================
# 内部工具函数
# ============================================================
def _resolve_sheets(
    wb: "openpyxl.Workbook",
    sheet: SheetSelector,
) -> List["openpyxl.worksheet.worksheet.Worksheet"]:
    """把 sheet 选择参数解析成具体的工作表对象列表。"""
    all_sheets = wb.worksheets

    if sheet is None:
        return list(all_sheets)

    if isinstance(sheet, (int, str)):
        sheet = [sheet]

    if not isinstance(sheet, (list, tuple)):
        raise TypeError(
            f"sheet 必须是 int / str / list / None，收到 {type(sheet).__name__}"
        )

    result: List["openpyxl.worksheet.worksheet.Worksheet"] = []
    for idx in sheet:
        if isinstance(idx, bool):  # bool 是 int 子类，单独拦截
            raise TypeError("sheet 不能是 bool 类型")
        if isinstance(idx, int):
            if idx < 0 or idx >= len(all_sheets):
                raise IndexError(
                    f"工作表索引 {idx} 越界，可用范围 0-{len(all_sheets) - 1}"
                )
            ws = all_sheets[idx]
        elif isinstance(idx, str):
            matched = [s for s in all_sheets if s.title == idx]
            if not matched:
                raise ValueError(
                    f"找不到名为 '{idx}' 的工作表，"
                    f"现有：{[s.title for s in all_sheets]}"
                )
            ws = matched[0]
        else:
            raise TypeError(
                f"sheet 列表元素必须是 int 或 str，收到 {type(idx).__name__}"
            )
        if ws not in result:
            result.append(ws)
    return result


def _process_sheet(
    ws: "openpyxl.worksheet.worksheet.Worksheet",
    max_workers: int = 8,
) -> None:
    """处理单个工作表：拆分所有合并单元格并回填值。

    步骤：
    1. 快照所有合并区域及其左上角值（在 unmerge 之前读取，否则取不到）。
    2. 取消所有合并。
    3. 用线程池把左上角值回填到区域内每个单元格。
    """
    # 1. 快照合并区域 + 左上角值
    merged_ranges = list(ws.merged_cells.ranges)
    if not merged_ranges:
        return  # 无合并单元格，直接返回

    snapshots: List[tuple] = []
    for rng in merged_ranges:
        top_left_value = ws.cell(row=rng.min_row, column=rng.min_col).value
        snapshots.append((rng, top_left_value))

    # 2. 取消所有合并
    for rng in merged_ranges:
        ws.unmerge_cells(str(rng))

    # 3. 回填值（线程池 + 锁，保护 openpyxl 非线程安全的写操作）
    if max_workers <= 1:
        for rng, value in snapshots:
            _fill_range(ws, rng, value)
        return

    lock = threading.Lock()

    def _task(args):
        rng, value = args
        with lock:
            _fill_range(ws, rng, value)

    with ThreadPoolExecutor(max_workers=max_workers) as pool:
        list(pool.map(_task, snapshots))


def _fill_range(
    ws: "openpyxl.worksheet.worksheet.Worksheet",
    rng: "openpyxl.worksheet.cell_range.CellRange",
    value: Any,
) -> None:
    """把 value 填到 rng 区域内的每个单元格。"""
    for row in range(rng.min_row, rng.max_row + 1):
        for col in range(rng.min_col, rng.max_col + 1):
            ws.cell(row=row, column=col, value=value)


def _sheet_to_rows(
    ws: "openpyxl.worksheet.worksheet.Worksheet",
) -> List[List[Any]]:
    """把工作表按行列读取成二维列表（自动按已用区域裁剪）。"""
    max_row = ws.max_row or 0
    max_col = ws.max_column or 0
    rows: List[List[Any]] = []
    for r in range(1, max_row + 1):
        row = [ws.cell(row=r, column=c).value for c in range(1, max_col + 1)]
        rows.append(row)
    return rows


def _rows_to_dict(
    rows: List[List[Any]],
    header: bool,
) -> Dict[str, Any]:
    """把二维行数据转成 {headers, rows} 结构。"""
    if not rows:
        return {"headers": [], "rows": []}

    if header:
        headers = [_to_str(h) for h in rows[0]]
        body = rows[1:]
    else:
        headers = [get_column_letter(i + 1) for i in range(len(rows[0]))]
        body = rows
    return {"headers": headers, "rows": body}


def _to_str(v: Any) -> str:
    """把任意值转成字符串，None 转空串。"""
    if v is None:
        return ""
    return str(v)


def _load_workbook(
    filepath: str,
    data_only: bool = True,
) -> "openpyxl.Workbook":
    """加载工作簿，做基本校验。"""
    if not os.path.exists(filepath):
        raise FileNotFoundError(f"文件不存在：{filepath}")
    if not str(filepath).lower().endswith((".xlsx", ".xlsm")):
        raise ValueError(
            f"仅支持 .xlsx / .xlsm 文件，收到：{filepath}"
            "（.xls 旧格式请先另存为 .xlsx）"
        )
    return openpyxl.load_workbook(filepath, data_only=data_only)


# ============================================================
# 公共 API
# ============================================================
def get_sheet_names(filepath: str) -> List[str]:
    """读取 Excel 文件的所有工作表名称（按顺序）。

    Args:
        filepath: Excel 文件路径。

    Returns:
        工作表名称列表。

    Example:
        >>> get_sheet_names("data.xlsx")
        ['Sheet1', '汇总', '明细']
    """
    wb = _load_workbook(filepath)
    return [ws.title for ws in wb.worksheets]


def split_and_fill(
    filepath: str,
    output: Optional[str] = None,
    sheet: SheetSelector = None,
    max_workers: int = 8,
) -> str:
    """自动识别并拆分 Excel 合并单元格，向每个被合并的单元格填入原左上角值。

    Args:
        filepath: 输入 Excel 文件路径（.xlsx / .xlsm）。
        output: 输出路径。
            - None：覆盖原文件；
            - ``*.xlsx`` / ``*.xlsm``：另存为新 Excel 文件；
            - ``*.csv``：另存为 CSV（此时 sheet 必须指向单个工作表）。
        sheet: 要处理的工作表。
            - None：处理所有工作表（默认）；
            - int：按索引选择（0 开始）；
            - str：按名称选择；
            - list：多选。
        max_workers: 线程池大小，用于并发回填值。<=1 表示单线程。

    Returns:
        实际写入的文件路径。

    Example:
        >>> split_and_fill("data.xlsx")                       # 覆盖原文件
        >>> split_and_fill("data.xlsx", output="clean.xlsx")  # 另存 xlsx
        >>> split_and_fill("data.xlsx", output="out.csv", sheet=0)  # 另存 csv
    """
    wb = _load_workbook(filepath)
    target_sheets = _resolve_sheets(wb, sheet)

    # CSV 输出只能保存单个工作表
    is_csv_output = output is not None and output.lower().endswith(".csv")
    if is_csv_output and len(target_sheets) != 1:
        raise ValueError(
            "输出为 CSV 时只能处理单个工作表，请用 sheet 指定一个工作表，"
            f"当前选中的工作表数量：{len(target_sheets)}"
        )

    for ws in target_sheets:
        _process_sheet(ws, max_workers=max_workers)

    if output is None:
        # 覆盖原文件
        wb.save(filepath)
        return filepath

    if is_csv_output:
        ws = target_sheets[0]
        _write_csv(ws, output)
    else:
        wb.save(output)
    return output


def to_csv(
    filepath: str,
    output: Optional[str] = None,
    sheet: SheetSelector = 0,
    max_workers: int = 8,
    encoding: str = "utf-8-sig",
) -> str:
    """处理 Excel 后另存为 CSV 文件。

    Args:
        filepath: 输入 Excel 文件路径。
        output: 输出 CSV 路径。None 时自动生成同名 .csv。
        sheet: 要处理的工作表（CSV 只能存一个，必须指向单个工作表）。
        max_workers: 线程池大小。
        encoding: CSV 文件编码，默认 utf-8-sig（带 BOM，Excel 直接打开不乱码）。

    Returns:
        实际写入的 CSV 文件路径。

    Example:
        >>> to_csv("data.xlsx")                    # 生成 data.csv
        >>> to_csv("data.xlsx", output="out.csv")  # 指定输出
    """
    wb = _load_workbook(filepath)

    # to_csv 默认只处理一个工作表
    if sheet is None:
        sheet = 0
    if isinstance(sheet, (list, tuple)):
        if len(sheet) != 1:
            raise ValueError("CSV 只能保存单个工作表，sheet 只能指定一个")
        sheet = sheet[0]

    target_sheets = _resolve_sheets(wb, sheet)
    ws = target_sheets[0]
    _process_sheet(ws, max_workers=max_workers)

    if output is None:
        output = os.path.splitext(filepath)[0] + ".csv"

    _write_csv(ws, output, encoding=encoding)
    return output


def _write_csv(
    ws: "openpyxl.worksheet.worksheet.Worksheet",
    output: str,
    encoding: str = "utf-8-sig",
) -> None:
    """把工作表内容写成 CSV。"""
    with open(output, "w", newline="", encoding=encoding) as f:
        writer = csv.writer(f)
        for row in ws.iter_rows(values_only=True):
            writer.writerow([("" if v is None else v) for v in row])


def to_data(
    filepath: str,
    sheet: SheetSelector = 0,
    header: bool = True,
    max_workers: int = 8,
) -> Dict[str, Any]:
    """处理 Excel 后返回原生 dict 数据（不落盘）。

    返回结构可直接喂给 pandas/polars：
        data = to_data("data.xlsx")
        import pandas as pd
        df = pd.DataFrame(data["rows"], columns=data["headers"])

    Args:
        filepath: 输入 Excel 文件路径。
        sheet: 工作表选择，默认第一个。
        header: True 时把第一行作为列名。
        max_workers: 线程池大小。

    Returns:
        {"headers": [...], "rows": [[...], ...], "sheet_name": str}
    """
    wb = _load_workbook(filepath)
    if sheet is None:
        sheet = 0
    target_sheets = _resolve_sheets(wb, sheet)
    ws = target_sheets[0]
    _process_sheet(ws, max_workers=max_workers)

    rows = _sheet_to_rows(ws)
    data = _rows_to_dict(rows, header)
    data["sheet_name"] = ws.title
    return data


def to_pandas(
    filepath: str,
    sheet: SheetSelector = 0,
    header: bool = True,
    max_workers: int = 8,
):
    """处理 Excel 后返回 pandas DataFrame。

    需要先安装 pandas：``pip install pandas``

    Args:
        filepath: 输入 Excel 文件路径。
        sheet: 工作表选择，默认第一个。
        header: True 时把第一行作为列名。
        max_workers: 线程池大小。

    Returns:
        pandas.DataFrame，合并单元格已全部填充。

    Example:
        >>> df = to_pandas("merged.xlsx")
        >>> print(df.head())
    """
    try:
        import pandas as pd
    except ImportError as e:
        raise ImportError(
            "to_pandas 需要 pandas，请先安装：pip install pandas"
        ) from e

    data = to_data(filepath, sheet=sheet, header=header, max_workers=max_workers)
    if header:
        return pd.DataFrame(data["rows"], columns=data["headers"])
    return pd.DataFrame(data["rows"])


def to_polars(
    filepath: str,
    sheet: SheetSelector = 0,
    header: bool = True,
    max_workers: int = 8,
):
    """处理 Excel 后返回 polars DataFrame。

    需要先安装 polars：``pip install polars``

    Args:
        filepath: 输入 Excel 文件路径。
        sheet: 工作表选择，默认第一个。
        header: True 时把第一行作为列名。
        max_workers: 线程池大小。

    Returns:
        polars.DataFrame，合并单元格已全部填充。

    Example:
        >>> df = to_polars("merged.xlsx")
        >>> print(df)
    """
    try:
        import polars as pl
    except ImportError as e:
        raise ImportError(
            "to_polars 需要 polars，请先安装：pip install polars"
        ) from e

    data = to_data(filepath, sheet=sheet, header=header, max_workers=max_workers)
    # 注意：polars 与 pandas 不同，pl.DataFrame(list_of_lists) 默认按列解释，
    # 这里用 orient="row" 明确按行传入，避免数据被错误转置。
    if header:
        return pl.DataFrame(data["rows"], schema=data["headers"], orient="row")
    return pl.DataFrame(data["rows"], orient="row")


# 别名：process 与 split_and_fill 等价，方便习惯不同的用户
process = split_and_fill
