import os
import openpyxl
from openpyxl.utils import column_index_from_string
import os
import shutil
import os
from openpyxl.utils import column_index_from_string

class ZairuFile:  # 类名建议用大驼峰
    def __init__(self, file_path, source_column, target_column, start_row, end_row):
        self.file_path = file_path
        self.source_column = source_column
        self.target_column = target_column
        self.start_row = start_row
        self.end_row = end_row

    def validate_config(self):
        """验证配置是否合法"""
        errors = []

        if not os.path.exists(self.file_path):
            errors.append(f"文件不存在: {self.file_path}")

        if not self.file_path.endswith(('.xlsx', '.xlsm', '.xltx', '.xltm')):
            errors.append("文件必须是 Excel 格式 (.xlsx, .xlsm, .xltx, .xltm)")

        try:
            column_index_from_string(self.source_column)
        except ValueError:
            errors.append(f"源列名无效: {self.source_column}")

        try:
            column_index_from_string(self.target_column)
        except ValueError:
            errors.append(f"目标列名无效: {self.target_column}")

        if self.start_row < 1:
            errors.append("开始行号必须 >= 1")

        if self.end_row < self.start_row:
            errors.append("结束行号必须 >= 开始行号")

        if errors:
            print("配置错误：")
            for err in errors:
                print(f"  ❌ {err}")
            return False
        return True