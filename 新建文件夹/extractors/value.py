"""
值提取器
"""
import re
from typing import Optional
from .base import BaseExtractor


class ResistorValueExtractor(BaseExtractor[str]):
    """电阻值提取器"""
    
    PATTERN = re.compile(r'\b(\d+\.?\d*\s*[RKMGrkmg]\d*)\b')
    ZERO_PATTERN = re.compile(r'\b(0{2,3})\b')#可能存在问题，两个0以上。
    
    def extract(self, text: str) -> Optional[str]:
        if not text:
            return None
        
        match = self.PATTERN.search(str(text))
        if match:
            return match.group(1).replace(' ', '').upper()
        
        match = self.ZERO_PATTERN.search(str(text))
        if match:
            return '0R'
        
        return None


class CapacitorValueExtractor(BaseExtractor[str]):
    """电容值提取器"""
    
    PATTERN = re.compile(r'\d+\.?\d*\s*[pnuµum]F?', re.IGNORECASE)
    FALLBACK_PATTERN = re.compile(r'\d{1,3}')
    
    def extract(self, text: str) -> Optional[str]:
        if not text:
            return None
        
        match = self.PATTERN.search(text)
        if match:
            return match.group()
        
        match = self.FALLBACK_PATTERN.search(text)
        if match:
            return match.group()
        
        return None


class VoltageExtractor(BaseExtractor[str]):
    """电压提取器"""
    
    PATTERN = re.compile(r'\b(\d+\.?\d*)\s*V\b', re.IGNORECASE)
    
    def extract(self, text: str) -> Optional[str]:
        if not text:
            return None
        
        match = self.PATTERN.search(str(text))
        if match:
            voltage = match.group(1)
            if '.' in voltage:
                voltage = voltage.rstrip('0').rstrip('.')
            return f"{voltage}V"
        return None


class PowerExtractor(BaseExtractor[str]):
    """功率提取器"""
    
    FRACTION_PATTERN = re.compile(r'\b(1/\d+)\s*W\b', re.IGNORECASE)
    DECIMAL_PATTERN = re.compile(r'\b(0\.\d+)\s*W\b', re.IGNORECASE)
    INTEGER_PATTERN = re.compile(r'\b(\d+)\s*W\b', re.IGNORECASE)
    
    FRACTION_MAP = {
        0.0625: '1/16W',
        0.125: '1/8W',
        0.25: '1/4W',
        0.5: '1/2W',
        1.0: '1W',
    }
    
    def extract(self, text: str) -> Optional[str]:
        if not text:
            return None
        
        # 分数格式
        match = self.FRACTION_PATTERN.search(str(text))
        if match:
            return match.group(0).upper()
        
        # 小数格式
        match = self.DECIMAL_PATTERN.search(str(text))
        if match:
            power = float(match.group(1))
            return self.FRACTION_MAP.get(power, f"{match.group(1)}W")
        
        # 整数格式
        match = self.INTEGER_PATTERN.search(str(text))
        if match:
            return f"{match.group(1)}W"
        
        return None


class ToleranceExtractor(BaseExtractor[str]):
    """精度/容差提取器"""
    
    PATTERN = re.compile(r'\d+\.?\d*[%％]')
    
    def extract(self, text: str) -> Optional[str]:
        if not text:
            return None
        
        match = self.PATTERN.search(text)
        if match:
            return match.group()
        return None