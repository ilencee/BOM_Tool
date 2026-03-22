'''
Author: error: error: git config user.name & please set dead value or install git && error: git config user.email & please set dead value or install git & please set dead value or install git
Date: 2026-03-22 19:13:08
LastEditors: error: error: git config user.name & please set dead value or install git && error: git config user.email & please set dead value or install git & please set dead value or install git
LastEditTime: 2026-03-22 22:15:31
FilePath: \新建文件夹\extractors\layer.py
Description: 

Copyright (c) 2026 by ${git_name_email}, All Rights Reserved. 
'''
"""
层级提取器
"""
import re
from typing import List, Dict, Optional, Tuple
from dataclasses import dataclass
from models import LayerType, DesignatorItem


class LayerExtractor:
    """层级提取器 - 处理位号和层级映射"""
    
    LAYER_ALIASES = {
        'TOP': LayerType.TOP, 'T': LayerType.TOP,'TopLayer': LayerType.TOP,
        'BOTTOM': LayerType.BOTTOM, 'B': LayerType.BOTTOM, 'BOT': LayerType.BOTTOM,'BottomLayer': LayerType.BOTTOM,
    }
    
    def __init__(self, 
                 designator_col: int = 0,    # 位号列，默认第1列(A列)
                 layer_col: int = 2):          # 层级列，默认第2列(B列)
        """
        初始化，可自定义列位置
        
        参数：
            designator_col: 位号所在列，0=A, 1=B, 2=C...
            layer_col: 层级所在列，0=A, 1=B, 2=C...
        """
        self.layer_dict: Dict[str, str] = {}
        self.designator_col = designator_col
        self.layer_col = layer_col
    
    def load_from_excel(self, 
                       file_path: str, 
                       sheet_name: str = 'ZB',
                       designator_col: Optional[int] = None,
                       layer_col: Optional[int] = None) -> 'LayerExtractor':
        """
        从Excel加载层级字典
        
        参数：
            file_path: Excel文件路径
            sheet_name: 工作表名称
            designator_col: 位号列（覆盖初始化设置）
            layer_col: 层级列（覆盖初始化设置）
        """
        import openpyxl
        
        # 使用传入的参数，或回退到初始化时的设置
        d_col = designator_col if designator_col is not None else self.designator_col
        l_col = layer_col if layer_col is not None else self.layer_col
        
        wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
        ws = wb[sheet_name]
        
        self.layer_dict = {}
        
        for row in ws.iter_rows(min_row=1, values_only=True):
            # 检查位号列是否存在且有值
            if not row or len(row) <= d_col or not row[d_col]:
                continue
            
            # 读取位号（指定列）
            designator = str(row[d_col]).strip().upper()
            
            # 读取层级（指定列），不存在则标记MISSING
            if len(row) > l_col and row[l_col]:
                layer = str(row[l_col]).strip().upper()
            else:
                layer = "MISSING"
            
            self.layer_dict[designator] = layer
        
        wb.close()
        return self
    
    def parse_layer(self, layer_str: str) -> LayerType:
        """解析层级字符串"""
        return self.LAYER_ALIASES.get(layer_str.upper(), LayerType.UNKNOWN)
    
    def extract_designators(self, text: str) -> List[DesignatorItem]:
        """从文本提取位号列表"""
        if not text:
            return []
        
        pattern = r'[A-Za-z]+\d+'
        matches = re.findall(pattern, str(text))
        
        # 去重并保持顺序
        seen = set()
        unique_items = []
        for m in matches:
            upper_m = m.upper()
            if upper_m not in seen:
                seen.add(upper_m)
                layer_str = self.layer_dict.get(upper_m, "MISSING")
                layer = self.parse_layer(layer_str)
                unique_items.append(DesignatorItem(name=upper_m, layer=layer))
        
        return unique_items
    
    def classify_designators(self, text: str) -> Tuple[str, str, int]:
        """
        分类位号为顶层和底层
        
        Returns:
            (top_str, bottom_str, count)
        """
        items = self.extract_designators(text)
        
        top_items = [item.name for item in items if item.is_top]
        bottom_items = [item.name for item in items if item.is_bottom]
        
        top_str = ",".join(top_items) if top_items else ""
        bottom_str = ",".join(bottom_items) if bottom_items else ""
        
        return top_str, bottom_str, len(items)