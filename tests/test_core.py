"""
Excel_Split_and_fill_merged_cells 核心功能测试。
"""

import csv
import os

import openpyxl
import pytest

from Excel_Split_and_fill_merged_cells import (
    get_sheet_names,
    split_and_fill,
    to_csv,
    to_data,
    to_pandas,
    to_polars,
)


# ============================================================
# get_sheet_names
# ============================================================
class TestGetSheetNames:
    def test_single_sheet(self, simple_merged_xlsx):
        assert get_sheet_names(simple_merged_xlsx) == ["Sheet1"]

    def test_multi_sheet(self, multi_sheet_xlsx):
        assert get_sheet_names(multi_sheet_xlsx) == ["第一表", "第二表"]

    def test_file_not_found(self):
        with pytest.raises(FileNotFoundError):
            get_sheet_names("not_exist.xlsx")


# ============================================================
# to_data
# ============================================================
class TestToData:
    def test_simple_merged(self, simple_merged_xlsx):
        data = to_data(simple_merged_xlsx)
        assert data["headers"] == ["姓名", "成绩"]
        # A1:A3 合并，左上角 "姓名"，拆分填充后 A2/A3 也应是 "姓名"
        assert data["rows"] == [["姓名", 95], ["姓名", 88]]
        assert data["sheet_name"] == "Sheet1"

    def test_simple_merged_filled_correctly(self, simple_merged_xlsx):
        """合并区域内的每个单元格都应被填入左上角的值。"""
        data = to_data(simple_merged_xlsx)
        # A1:A3 合并，左上角是 "姓名"，拆分后 A2、A3 也应该是 "姓名"
        # header=True 时第一行作为 headers，所以 rows 是第 2、3 行
        # A2、A3 应该是 "姓名"
        for row in data["rows"]:
            assert row[0] == "姓名"

    def test_multi_merged(self, multi_merged_xlsx):
        data = to_data(multi_merged_xlsx)
        # A1:B1 横向合并 "部门"，header=True 后第一行作为 headers
        # 所以 headers = ["部门", "部门"]？不对，A1:B1 合并后 B1 也是 "部门"
        assert data["headers"] == ["部门", "部门"]
        # A2:A3 纵向合并 "技术"
        for row in data["rows"]:
            assert row[0] == "技术"

    def test_no_merge(self, no_merge_xlsx):
        data = to_data(no_merge_xlsx)
        assert data["headers"] == ["姓名", "部门", "成绩"]
        assert data["rows"] == [
            ["张三", "技术", 95],
            ["李四", "产品", 88],
        ]

    def test_sheet_by_name(self, multi_sheet_xlsx):
        data = to_data(multi_sheet_xlsx, sheet="第二表")
        assert data["sheet_name"] == "第二表"

    def test_sheet_by_index(self, multi_sheet_xlsx):
        data = to_data(multi_sheet_xlsx, sheet=1)
        assert data["sheet_name"] == "第二表"

    def test_header_false(self, simple_merged_xlsx):
        data = to_data(simple_merged_xlsx, header=False)
        # header=False 时 headers 是列字母
        assert data["headers"] == ["A", "B"]
        # 所有行都在 rows 里（含表头行）
        assert len(data["rows"]) == 3

    def test_invalid_sheet_index(self, simple_merged_xlsx):
        with pytest.raises(IndexError):
            to_data(simple_merged_xlsx, sheet=99)

    def test_invalid_sheet_name(self, simple_merged_xlsx):
        with pytest.raises(ValueError):
            to_data(simple_merged_xlsx, sheet="不存在")

    def test_no_merge_file_passthrough(self, no_merge_xlsx):
        """无合并单元格的文件应原样返回数据。"""
        data = to_data(no_merge_xlsx)
        assert len(data["rows"]) == 2


# ============================================================
# to_pandas
# ============================================================
class TestToPandas:
    def test_returns_dataframe(self, simple_merged_xlsx):
        df = to_pandas(simple_merged_xlsx)
        pd = pytest.importorskip("pandas")
        assert isinstance(df, pd.DataFrame)

    def test_columns(self, simple_merged_xlsx):
        df = to_pandas(simple_merged_xlsx)
        assert list(df.columns) == ["姓名", "成绩"]

    def test_filled_values(self, simple_merged_xlsx):
        df = to_pandas(simple_merged_xlsx)
        # 合并单元格已填充
        assert df.iloc[0, 0] == "姓名"
        assert df.iloc[1, 0] == "姓名"


# ============================================================
# to_polars
# ============================================================
class TestToPolars:
    def test_returns_dataframe(self, simple_merged_xlsx):
        pl = pytest.importorskip("polars")
        df = to_polars(simple_merged_xlsx)
        assert isinstance(df, pl.DataFrame)

    def test_columns(self, simple_merged_xlsx):
        pl = pytest.importorskip("polars")
        df = to_polars(simple_merged_xlsx)
        assert df.columns == ["姓名", "成绩"]


# ============================================================
# split_and_fill - 覆盖原文件
# ============================================================
class TestSplitAndFillOverwrite:
    def test_overwrite_original(self, simple_merged_xlsx):
        result = split_and_fill(simple_merged_xlsx)
        assert result == simple_merged_xlsx
        # 重新打开验证
        wb = openpyxl.load_workbook(simple_merged_xlsx)
        ws = wb["Sheet1"]
        # 应无合并单元格
        assert list(ws.merged_cells.ranges) == []
        # A1、A2、A3 都应是 "姓名"
        assert ws.cell(row=1, column=1).value == "姓名"
        assert ws.cell(row=2, column=1).value == "姓名"
        assert ws.cell(row=3, column=1).value == "姓名"

    def test_overwrite_multi_sheet(self, multi_sheet_xlsx):
        split_and_fill(multi_sheet_xlsx, sheet=None)
        wb = openpyxl.load_workbook(multi_sheet_xlsx)
        for ws in wb.worksheets:
            assert list(ws.merged_cells.ranges) == []


# ============================================================
# split_and_fill - 另存 xlsx
# ============================================================
class TestSplitAndFillNewXlsx:
    def test_save_new_xlsx(self, simple_merged_xlsx, tmp_path):
        out = os.path.join(tmp_path, "output.xlsx")
        result = split_and_fill(simple_merged_xlsx, output=out)
        assert result == out
        assert os.path.exists(out)
        # 原文件应未被修改
        wb_orig = openpyxl.load_workbook(simple_merged_xlsx)
        assert len(list(wb_orig["Sheet1"].merged_cells.ranges)) == 1
        # 新文件应已拆分
        wb_new = openpyxl.load_workbook(out)
        assert list(wb_new["Sheet1"].merged_cells.ranges) == []
        assert wb_new["Sheet1"].cell(row=2, column=1).value == "姓名"


# ============================================================
# split_and_fill - 另存 csv
# ============================================================
class TestSplitAndFillCSV:
    def test_output_csv(self, simple_merged_xlsx, tmp_path):
        out = os.path.join(tmp_path, "out.csv")
        result = split_and_fill(simple_merged_xlsx, output=out, sheet=0)
        assert result == out
        assert os.path.exists(out)
        with open(out, "r", encoding="utf-8-sig") as f:
            reader = list(csv.reader(f))
        # 第一行表头
        assert reader[0][0] == "姓名"
        # 第 2、3 行的 A 列也应被填成 "姓名"
        assert reader[1][0] == "姓名"
        assert reader[2][0] == "姓名"

    def test_csv_multi_sheet_raises(self, multi_sheet_xlsx, tmp_path):
        """输出 csv 时不能处理多个工作表。"""
        out = os.path.join(tmp_path, "out.csv")
        with pytest.raises(ValueError):
            split_and_fill(multi_sheet_xlsx, output=out, sheet=None)


# ============================================================
# to_csv
# ============================================================
class TestToCsv:
    def test_default_output_name(self, simple_merged_xlsx):
        result = to_csv(simple_merged_xlsx)
        expected = os.path.splitext(simple_merged_xlsx)[0] + ".csv"
        assert result == expected
        assert os.path.exists(result)
        with open(result, "r", encoding="utf-8-sig") as f:
            reader = list(csv.reader(f))
        assert reader[0] == ["姓名", "成绩"]

    def test_custom_output(self, simple_merged_xlsx, tmp_path):
        out = os.path.join(tmp_path, "custom.csv")
        result = to_csv(simple_merged_xlsx, output=out)
        assert result == out

    def test_csv_content_filled(self, multi_merged_xlsx, tmp_path):
        out = os.path.join(tmp_path, "filled.csv")
        to_csv(multi_merged_xlsx, output=out)
        with open(out, "r", encoding="utf-8-sig") as f:
            rows = list(csv.reader(f))
        # A2:A3 合并 "技术"，应被填充
        assert rows[1][0] == "技术"
        assert rows[2][0] == "技术"


# ============================================================
# 边界 / 错误处理
# ============================================================
class TestEdgeCases:
    def test_invalid_file_extension(self, tmp_path):
        fp = os.path.join(tmp_path, "data.xls")
        # 创建一个假文件
        with open(fp, "w") as f:
            f.write("fake")
        with pytest.raises(ValueError):
            split_and_fill(fp)

    def test_file_not_found(self):
        with pytest.raises(FileNotFoundError):
            split_and_fill("not_exist.xlsx")

    def test_no_merge_no_error(self, no_merge_xlsx, tmp_path):
        """无合并单元格的文件不应报错。"""
        out = os.path.join(tmp_path, "no_merge_out.xlsx")
        split_and_fill(no_merge_xlsx, output=out)
        wb = openpyxl.load_workbook(out)
        ws = wb["Sheet1"]
        assert ws.cell(row=1, column=1).value == "姓名"

    def test_sheet_list_selection(self, multi_sheet_xlsx):
        """用列表选择多个工作表。"""
        split_and_fill(multi_sheet_xlsx, sheet=[0, 1])
        wb = openpyxl.load_workbook(multi_sheet_xlsx)
        for ws in wb.worksheets:
            assert list(ws.merged_cells.ranges) == []

    def test_max_workers_one(self, simple_merged_xlsx):
        """单线程模式应正常工作。"""
        data = to_data(simple_merged_xlsx, max_workers=1)
        for row in data["rows"]:
            assert row[0] == "姓名"

    def test_to_csv_list_sheet_raises(self, multi_sheet_xlsx, tmp_path):
        """to_csv 不允许 sheet 为多元素列表。"""
        out = os.path.join(tmp_path, "x.csv")
        with pytest.raises(ValueError):
            to_csv(multi_sheet_xlsx, output=out, sheet=[0, 1])
