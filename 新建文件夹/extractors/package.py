'''
Author: error: error: git config user.name & please set dead value or install git && error: git config user.email & please set dead value or install git & please set dead value or install git
Date: 2026-03-22 19:13:08
LastEditors: error: error: git config user.name & please set dead value or install git && error: git config user.email & please set dead value or install git & please set dead value or install git
LastEditTime: 2026-03-22 19:15:34
FilePath: \新建文件夹\extractors\package.py
Description: 

Copyright (c) 2026 by ${git_name_email}, All Rights Reserved. 
'''
"""
封装提取器
"""
import re
from typing import Optional, Set
from .base import BaseExtractor


class PackageExtractor(BaseExtractor[str]):
    """封装尺寸提取器"""
    
    # 标准贴片封装
    STANDARD_PACKAGES = {'0402', '0603', '0805', '1206', '1210', '1812', '2010', '2512'}
    PATTERN = re.compile(r'\b(0402|0603|0805|1206|1210|1812|2010|2512)\b')
    
    def extract(self, text: str) -> Optional[str]:
        if not text:
            return None
        
        match = self.PATTERN.search(str(text))
        if match:
            return match.group(1)
        return None


class MountTypeChecker:
    """安装方式检查器"""
    
    # THT封装分类
    THT_PACKAGES = {
        '电阻': ['AXIAL-0.3', 'AXIAL-0.4', 'AXIAL-0.5', 'VR-5', 'VR-10', 'RH', 'RJ'],
        '电容': ['RAD-0.1', 'RAD-0.2', 'RAD-0.3', 'RB-5', 'RB-7.5', 'CAN', 'ELEC-RAD'],
        '二极管': ['DO-35', 'DO-41', 'DO-15', 'DIODE-0.4', 'DIODE-0.7'],
        '三极管': ['TO-92', 'TO-126', 'TO-220', 'TO-3', 'TO-18'],
        '集成电路': ['DIP-8', 'DIP-14', 'DIP-16', 'DIP-20', 'DIP-28', 'DIP-40'],
    }
    
    # THT关键字
    THT_KEYWORDS = ['DIP', 'AXIAL', 'RAD', 'TO-', 'SIP', 'ZIP', 'DB', 'HEADER',
                    'VR-', 'CAN', 'ELEC-', 'EI-', 'EE-', 'FUSE', 'BUZZER', 'BAT-',
                    'HC-49', 'SW-', 'IDC-', 'RJ', 'RH']
    
    @classmethod
    def get_mount_type(cls, package: Optional[str], component_type: Optional[str] = None) -> str:
        """判断安装方式"""
        if not package:
            return 'N/A'
        
        package_upper = package.upper().strip()
        
        # 按类型精确匹配
        if component_type and component_type in cls.THT_PACKAGES:
            for tht_pkg in cls.THT_PACKAGES[component_type]:
                if package_upper == tht_pkg.upper():
                    return '人工插件'
        
        # 全局匹配
        for pkg_list in cls.THT_PACKAGES.values():
            for tht_pkg in pkg_list:
                if package_upper == tht_pkg.upper():
                    return '人工插件'
        
        # 关键字匹配
        for keyword in cls.THT_KEYWORDS:
            if keyword.upper() in package_upper:
                return '人工插件'
        
        return 'SMT'