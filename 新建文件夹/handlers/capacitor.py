"""
电容处理器
"""
import re
from typing import Optional  # 添加这行
from models import ComponentSpec, ComponentType
from extractors import (
    CapacitorValueExtractor,
    PackageExtractor,
    VoltageExtractor
)
from .base import ComponentHandler


class CapacitorHandler(ComponentHandler):
    """电容处理器"""
    
    component_type = ComponentType.CAPACITOR
    
    # 温度特性代码
    TEMP_CODES = ['NP0', 'NPO', 'C0G', 'X7R', 'X5R', 'Y5V', 'Z5U', 'X8R', 'X6S', 'X7S', 'U2J', 'U2K']
    
    def __init__(self):
        self.value_extractor = CapacitorValueExtractor()
        self.package_extractor = PackageExtractor()
        self.voltage_extractor = VoltageExtractor()
        self.temp_pattern = re.compile(rf'\b({"|".join(self.TEMP_CODES)})\b', re.IGNORECASE)
    
    def can_handle(self, description: str) -> bool:
        return '电容' in description
    
    def process(self, text: str) -> ComponentSpec:
        spec = ComponentSpec(raw_text=text)
        
        # 提取容值
        raw_value = self.value_extractor.extract(text)
        spec.value = self._standardize_capacitor(raw_value) if raw_value else None
        
        # 提取封装
        spec.package = self.package_extractor.extract(text)
        
        # 提取电压
        spec.voltage = self.voltage_extractor.extract(text)
        
        # 提取温度特性
        match = self.temp_pattern.search(str(text))
        if match:
            spec.temp_coefficient = match.group(1).upper()
        
        return spec
    
    def format_output(self, spec: ComponentSpec) -> str:
        parts = []
        if spec.value:
            parts.append(spec.value)
        if spec.package:
            parts.append(spec.package)
        if spec.voltage:
            parts.append(spec.voltage)
        if spec.temp_coefficient:
            parts.append(spec.temp_coefficient)
        
        return " ".join(parts) if parts else spec.raw_text
    
    def _standardize_capacitor(self, value: str) -> str:
        """标准化电容值"""
        # 解析已有单位
        match = re.match(r'(\d+\.?\d*)\s*([pnuµum])F?', value, re.IGNORECASE)
        if match:
            num = float(match.group(1))
            unit = match.group(2).lower()
            
            # 转换为pF
            unit_to_pf = {'p': 1, 'n': 1000, 'u': 1000000, 'µ': 1000000, 'm': 1000000000}
            pf_value = num * unit_to_pf.get(unit, 1)
            
            # 100pF及以下保留pF
            if pf_value <= 100:
                return f"{int(pf_value)}pF" if pf_value == int(pf_value) else f"{pf_value}pF"
            
            # 尝试数字表示法
            daima = self._pf_to_daima(pf_value)
            if daima:
                return daima
            
            # 转nF
            nf_value = pf_value / 1000
            result = f"{int(nf_value)}nF" if nf_value == int(nf_value) else f"{nf_value:.2f}nF"
            return result.rstrip('0').rstrip('.').replace('.00', '')
        
        # 纯数字处理
        if re.match(r'^\d{1,3}$', value):
            num = int(value)
            if num >= 102:
                return value
            else:
                return f"{num}pF"
        
        return value
    
    def _pf_to_daima(self, pf_value: float) -> Optional[str]:
        """pF值转数字表示法（如104）"""
        if pf_value < 1000:
            return None
        
        for power in range(1, 10):
            base = pf_value / (10 ** power)
            if 1 <= base < 100:
                base_int = int(round(base))
                return f"{base_int}{power}"
        return None