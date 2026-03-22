"""
Excel服务 - 封装所有Excel操作
"""
import os
import subprocess
import time
import re  # 添加这行
from typing import Optional, List, Dict, Any, Callable
from contextlib import contextmanager
import openpyxl
from openpyxl.styles import Font, Alignment
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.styles import Alignment

class ExcelService:
    """Excel服务类"""
    
    def __init__(self, file_path: str):
        self.file_path = file_path
        self.workbook: Optional[openpyxl.Workbook] = None
        self.worksheet: Optional[openpyxl.Worksheet] = None
    
    @contextmanager
    def open(self, sheet_name: Optional[str] = None, close_others: bool = True):
        """上下文管理器打开工作簿"""
        if close_others:
            self._close_excel_processes()
        
        try:
            self.workbook = openpyxl.load_workbook(self.file_path)
            self.worksheet = self.workbook[sheet_name] if sheet_name else self.workbook.active
            yield self
        finally:
            if self.workbook:
                self.workbook.close()
                self.workbook = None
                self.worksheet = None
    
    def _close_excel_processes(self):
        """关闭Excel进程"""
        try:
            subprocess.run(['taskkill', '/F', '/IM', 'EXCEL.EXE'],
                          capture_output=True, check=False)
            time.sleep(2)
        except Exception:
            pass
    
    def read_cell(self, row: int, col: Any) -> Any:
        """读取单元格"""
        if isinstance(col, str):
            col = column_index_from_string(col)
        return self.worksheet.cell(row=row, column=col).value
    
    def write_cell(self, row: int, col: Any, value: Any, font: Optional[Font] = None):
        """写入单元格"""
        if isinstance(col, str):
            col = column_index_from_string(col)
        
        cell = self.worksheet.cell(row=row, column=col)
        cell.value = value
        
        if font:
            cell.font = font
    
    def set_range_font(self, start_row: int, end_row: int, 
                       start_col: int, end_col: int):
        """设置范围内字体"""
        for row in range(start_row, end_row + 1):
            for col in range(start_col, end_col + 1):
                cell = self.worksheet.cell(row=row, column=col)
                value = str(cell.value) if cell.value else ""
                
                # 判断是否包含中文
                has_chinese = bool(re.search(r'[\u4e00-\u9fff]', value))
                font_name = '仿宋' if has_chinese else 'Times New Roman'
                
                cell.font = Font(name=font_name, color='000000', size=11)


    def set_range_alignment(self, start_row: int, end_row: int, 
                        start_col: int, end_col: int, 
                        wrap_text: bool = True):
        """
        设置范围内单元格居中及对齐方式
        :param wrap_text: 是否自动换行，默认开启
        """
        # 定义对齐样式：水平居中 + 垂直居中
        center_alignment = Alignment(
            horizontal='center', 
            vertical='center', 
            wrap_text=wrap_text
        )

        for row in range(start_row, end_row + 1):
            for col in range(start_col, end_col + 1):
                cell = self.worksheet.cell(row=row, column=col)
                cell.alignment = center_alignment
    
    def enable_filter(self, header_row: int = 1):
        """启用筛选"""
        max_row = self.worksheet.max_row
        max_col = self.worksheet.max_column
        self.worksheet.auto_filter.ref = f"A{header_row}:{get_column_letter(max_col)}{max_row}"
    
    def save(self, output_path: Optional[str] = None):
        """保存工作簿"""
        save_path = output_path or self.file_path
        self.workbook.save(save_path)
        return save_path
    
    def iter_rows(self, min_row: int, max_row: int, 
                  col_map: Dict[str, str]) -> List[Dict[str, Any]]:
        """迭代行数据"""
        result = []
        col_idx = {k: column_index_from_string(v) for k, v in col_map.items()}
        
        for row in range(min_row, max_row + 1):
            row_data = {k: self.read_cell(row, v) for k, v in col_idx.items()}
            row_data['_row'] = row
            result.append(row_data)
        
        return result


class ExcelFontHelper:
    """字体辅助类"""
    
    @staticmethod
    def create_font(name: str, size: int = 11, color: str = '000000') -> Font:
        return Font(name=name, size=size, color=color)
    
    @staticmethod
    def auto_font(text: str) -> Font:
        """根据内容自动选择字体"""
        has_chinese = bool(re.search(r'[\u4e00-\u9fff]', str(text)))
        name = '仿宋' if has_chinese else 'Times New Roman'
        return Font(name=name, color='000000', size=11)