"""Excel 数据读取器。"""

from pathlib import Path
from typing import List, Dict, Any, Optional

import openpyxl


class DataReader:
    """从 Excel 读取供应商数据。每行一个字典，列名来自表头行。"""

    def __init__(self, data_path: str, sheet_name: Optional[str] = None,
                 header_row: int = 1, data_start_row: int = 2):
        self.data_path = data_path
        self.sheet_name = sheet_name
        self.header_row = header_row
        self.data_start_row = data_start_row

    def read(self) -> List[Dict[str, Any]]:
        """读取 Excel 数据，返回 [{列名: 值}, ...]。"""
        path = Path(self.data_path)
        if not path.exists():
            raise FileNotFoundError(f"数据源文件不存在: {self.data_path}")

        wb = openpyxl.load_workbook(str(path), data_only=True)
        ws = wb[self.sheet_name] if self.sheet_name else wb.active

        # 读取表头
        headers = []
        for col in range(1, ws.max_column + 1):
            val = ws.cell(row=self.header_row, column=col).value
            if val is not None:
                headers.append(str(val).strip())

        # 读取数据行
        rows = []
        for row_idx in range(self.data_start_row, ws.max_row + 1):
            row_data = {}
            all_none = True
            for col_idx, header in enumerate(headers, start=1):
                cell = ws.cell(row=row_idx, column=col_idx)
                row_data[header] = cell.value
                if cell.value is not None:
                    all_none = False
            if not all_none:
                rows.append(row_data)

        wb.close()
        return rows

    def read_detail(self, sheet_name: str = None, match_column: str = None,
                    match_value: str = None) -> List[Dict[str, Any]]:
        """读取供货清单明细数据。

        Args:
            sheet_name: 明细数据所在 sheet 名。None 则默认用 data_start_row 逻辑。
            match_column: 用于匹配的列名（如 "供应商名称"）。None 则不过滤。
            match_value: 要匹配的值。None 则不过滤。

        Returns:
            明细数据行列表，每行为 dict。
        """
        path = Path(self.data_path)
        if not path.exists():
            raise FileNotFoundError(f"数据源文件不存在: {self.data_path}")

        wb = openpyxl.load_workbook(str(path), data_only=True)

        # 确定 sheet
        if sheet_name and sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            ws = wb[self.sheet_name] if self.sheet_name else wb.active

        # 读取表头
        headers = []
        for col in range(1, ws.max_column + 1):
            val = ws.cell(row=self.header_row, column=col).value
            if val is not None:
                headers.append(str(val).strip())

        # 确定 match_column 的列索引
        match_col_idx = None
        if match_column:
            for i, h in enumerate(headers):
                if h == match_column:
                    match_col_idx = i + 1  # 1-based
                    break

        # 读取数据行
        rows = []
        for row_idx in range(self.data_start_row, ws.max_row + 1):
            # 如果指定了匹配列和值，检查是否匹配
            if match_col_idx is not None and match_value is not None:
                cell_val = ws.cell(row=row_idx, column=match_col_idx).value
                if cell_val is None or str(cell_val).strip() != str(match_value).strip():
                    continue

            row_data = {}
            all_none = True
            for col_idx, header in enumerate(headers, start=1):
                cell = ws.cell(row=row_idx, column=col_idx)
                row_data[header] = cell.value
                if cell.value is not None:
                    all_none = False
            if not all_none:
                rows.append(row_data)

        wb.close()
        return rows

    def read_with_validation(self, required_placeholders: set) -> tuple:
        """读取数据并校验列覆盖情况。返回 (rows, warnings)。"""
        rows = self.read()
        if not rows:
            return rows, ["没有有效数据行"]

        headers = set(rows[0].keys())
        missing_in_template = [k for k in headers if k not in required_placeholders]
        missing_in_data = [k for k in required_placeholders if k not in headers]

        warnings = []
        if missing_in_data:
            warnings.append(f"模板中的占位符 {missing_in_data} 在 Excel 中无对应列")
        if missing_in_template:
            warnings.append(f"Excel 中的列 {missing_in_template} 在模板中无对应占位符")

        return rows, warnings
