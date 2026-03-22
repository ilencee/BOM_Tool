'''
Author: error: error: git config user.name & please set dead value or install git && error: git config user.email & please set dead value or install git & please set dead value or install git
Date: 2026-03-22 19:13:08
LastEditors: error: error: git config user.name & please set dead value or install git && error: git config user.email & please set dead value or install git & please set dead value or install git
LastEditTime: 2026-03-22 21:24:25
FilePath: \新建文件夹\extractors\base.py
Description: 

Copyright (c) 2026 by ${git_name_email}, All Rights Reserved. 
'''
"""
提取器基类
"""
from abc import ABC, abstractmethod
from typing import TypeVar, Generic, Optional

T = TypeVar('T')# 定义类型变量（可以是 str, int, float 等）


class BaseExtractor(ABC, Generic[T]):
    """提取器基类"""
    
    @abstractmethod
    def extract(self, text: str) -> Optional[T]:
        """从文本中提取值"""
        pass
    
    def extract_or_default(self, text: str, default: T = None) -> Optional[T]:
        """提取值，失败返回默认值"""
        try:
            result = self.extract(text)
            return result if result is not None else default
        except Exception:
            return default