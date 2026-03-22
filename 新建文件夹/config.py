'''
Author: error: error: git config user.name & please set dead value or install git && error: git config user.email & please set dead value or install git & please set dead value or install git
Date: 2026-03-22 19:11:21
LastEditors: error: error: git config user.name & please set dead value or install git && error: git config user.email & please set dead value or install git & please set dead value or install git
LastEditTime: 2026-03-22 19:40:08
FilePath: \新建文件夹\config.py
Description: 

Copyright (c) 2026 by ${git_name_email}, All Rights Reserved. 
'''
"""
配置管理模块 - 支持环境变量和配置文件
"""
import os
from dataclasses import dataclass
from typing import Optional
import json


@dataclass
class ExcelConfig:
    """Excel处理配置"""
    header_row: int = 5
    start_row: int = 6
    end_row: int = 100
    read_col: str = "G"
    write_col: str = "U"
    
    # 列映射
    column_map: dict = None
    
    def __post_init__(self):
        if self.column_map is None:
            self.column_map = {
                '序号': 'A',
                '位号': 'J',
                '型号': 'C',
                '描述': 'F',
                '规格': 'G',
                '封装': 'H',
                '数量': 'K',
                '备注': 'I',
            }


@dataclass
class FilePathConfig:
    """文件路径配置"""
    source_file: str = r"C:\Users\86249\Desktop\小天鹅3D位移模块BOM-E1.0.xlsx"
    layer_file: str = r"C:\Users\86249\Desktop\ZB.xlsx"
    output_suffix: str = "_done"
    
    @property
    def output_file(self) -> str:
        base, ext = os.path.splitext(self.source_file)
        return f"{base}{self.output_suffix}{ext}"


class ConfigManager:
    """配置管理器 - 支持从文件、环境变量加载"""
    
    _instance = None
    
    def __new__(cls):
        if cls._instance is None:
            cls._instance = super().__new__(cls)
            cls._instance._initialized = False
        return cls._instance
    
    def __init__(self):
        if self._initialized:
            return
        self.excel = ExcelConfig()
        self.paths = FilePathConfig()
        self._initialized = True
    
    def load_from_file(self, config_path: str):
        """从JSON文件加载配置"""
        with open(config_path, 'r', encoding='utf-8') as f:
            data = json.load(f)
        
        if 'excel' in data:
            self.excel = ExcelConfig(**data['excel'])
        if 'paths' in data:
            self.paths = FilePathConfig(**data['paths'])
    
    def load_from_env(self):
        """从环境变量加载配置"""
        if 'BOM_SOURCE_FILE' in os.environ:
            self.paths.source_file = os.environ['BOM_SOURCE_FILE']
        if 'BOM_LAYER_FILE' in os.environ:
            self.paths.layer_file = os.environ['BOM_LAYER_FILE']


# 全局配置实例
config = ConfigManager()