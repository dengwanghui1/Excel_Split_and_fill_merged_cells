"""
测试 fixtures：用 openpyxl 生成带合并单元格的测试 xlsx 文件。
"""

import os

import openpyxl
from openpyxl.utils import get_column_letter

import pytest


def write_xlsx(filepath, sheets):
    """用 openpyxl 生成测试用 xlsx 文件。

    Args:
        filepath: 输出路径。
        sheets: list of dict，每个 dict 描述一个工作表：
            {
                "name": "Sheet1",
                "data": [[v, v, ...], ...],   # 二维数据，None 表示空
                "merges": ["A1:A3", "B1:B1"],  # 合并区域列表
            }
    """
    wb = openpyxl.Workbook()
    # 删除默认 sheet
    wb.remove(wb.active)

    for spec in sheets:
        ws = wb.create_sheet(title=spec["name"])
        data = spec.get("data", [])
        for r, row in enumerate(data, 1):
            for c, val in enumerate(row, 1):
                if val is not None:
                    ws.cell(row=r, column=c, value=val)
        for merge in spec.get("merges", []):
            ws.merge_cells(merge)

    wb.save(filepath)
    return filepath


@pytest.fixture
def simple_merged_xlsx(tmp_path):
    """单工作表，纵向合并 + 横向表头。

        A      B
    1  姓名   成绩      (A1:A3 纵向合并)
    2        95
    3        88
    """
    fp = os.path.join(tmp_path, "simple_merged.xlsx")
    return write_xlsx(
        fp,
        [
            {
                "name": "Sheet1",
                "data": [["姓名", "成绩"], [None, 95], [None, 88]],
                "merges": ["A1:A3"],
            }
        ],
    )


@pytest.fixture
def multi_merged_xlsx(tmp_path):
    """多列合并：纵向 + 横向都有。

        A      B
    1  部门   工资      (A1:B1 横向合并)
    2  技术   9500
    3  技术   9600      (A2:A3 纵向合并)
    """
    fp = os.path.join(tmp_path, "multi_merged.xlsx")
    return write_xlsx(
        fp,
        [
            {
                "name": "明细",
                "data": [
                    ["部门", None],
                    ["技术", 9500],
                    ["技术", 9600],
                ],
                "merges": ["A1:B1", "A2:A3"],
            }
        ],
    )


@pytest.fixture
def no_merge_xlsx(tmp_path):
    """无合并单元格。"""
    fp = os.path.join(tmp_path, "no_merge.xlsx")
    return write_xlsx(
        fp,
        [
            {
                "name": "Sheet1",
                "data": [
                    ["姓名", "部门", "成绩"],
                    ["张三", "技术", 95],
                    ["李四", "产品", 88],
                ],
            }
        ],
    )


@pytest.fixture
def multi_sheet_xlsx(tmp_path):
    """多工作表，每个都有合并单元格。"""
    fp = os.path.join(tmp_path, "multi_sheet.xlsx")
    return write_xlsx(
        fp,
        [
            {
                "name": "第一表",
                "data": [["姓名", "成绩"], [None, 95], [None, 88]],
                "merges": ["A1:A3"],
            },
            {
                "name": "第二表",
                "data": [["部门", None], ["技术", 100], ["技术", 200]],
                "merges": ["A1:B1", "A2:A3"],
            },
        ],
    )
