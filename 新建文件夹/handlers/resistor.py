"""
电阻处理器
"""
import re
from typing import Optional  # 添加这行
from models import ComponentSpec, ComponentType
from extractors import (
    ResistorValueExtractor,
    PackageExtractor,
    ToleranceExtractor,
    PowerExtractor
)
from .base import ComponentHandler


class ResistorHandler(ComponentHandler):
    """电阻处理器"""
    
    component_type = ComponentType.RESISTOR
    
    # 封装标准功率对照表
    STANDARD_POWER_MAP = {
        '0402': None,
        '0603': '1/16W',
        '0805': '1/8W',
        '1206': '1/4W',
        '1210': '1/4W',
        '1812': '1/2W',
        '2010': '1/2W',
        '2512': '1W',
    }
    
    def __init__(self):
        self.value_extractor = ResistorValueExtractor()
        self.package_extractor = PackageExtractor()
        self.tolerance_extractor = ToleranceExtractor()
        self.power_extractor = PowerExtractor()
    
    def can_handle(self, description: str) -> bool:
        return '电阻' in description
    
    def process(self, text: str) -> ComponentSpec:
        spec = ComponentSpec(raw_text=text)
        
        # 提取阻值
        spec.value = self.value_extractor.extract(text)
        if spec.value:
            spec.value = self._convert_resistor_value(spec.value)
        
        # 提取封装
        spec.package = self.package_extractor.extract(text)
        
        # 提取精度
        spec.tolerance = self.tolerance_extractor.extract(text)
        
        # 提取并对比功率
        raw_power = self.power_extractor.extract(text)
        spec.power = self._compare_power(raw_power, spec.package)
        
        return spec
    
    def format_output(self, spec: ComponentSpec) -> str:
        parts = []
        if spec.value:
            parts.append(spec.value)
        if spec.package:
            parts.append(spec.package)
        if spec.tolerance:
            parts.append(spec.tolerance)
        if spec.power:
            parts.append(spec.power)
        
        return " ".join(parts) if parts else spec.raw_text
    
    def _convert_resistor_value(self, value_str: str) -> str:
        """转换电阻值为标准格式"""
        value_str = str(value_str).strip()
        
        # 匹配电阻格式
        match = re.match(r'^(\d+)([RrKkMm])(\d*)$', value_str)
        if not match:
            return value_str
        
        num1, unit, num2 = match.groups()
        unit = unit.upper()
        
        # 构建完整数字
        if num2:
            number = f"{num1}.{num2}"
        else:
            number = num1
        
        # 单位映射
        unit_map = {'R': 'Ω', 'K': 'kΩ', 'M': 'MΩ'}
        full_unit = unit_map.get(unit, unit)
        
        # 去除多余零
        if '.' in number:
            number = number.rstrip('0').rstrip('.')
        
        return f"{number}{full_unit}"
    
    def _compare_power(self, power: Optional[str], package: Optional[str]) -> Optional[str]:
        """对比功率与封装标准"""
        if not power or not package:
            return power
        
        standard = self.STANDARD_POWER_MAP.get(package.upper())
        
        # 无标准或功率不等于标准，返回功率
        if not standard or power != standard:
            return power
        
        # 常规功率，返回None（不显示）
        return None