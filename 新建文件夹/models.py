"""
数据模型定义
"""
from dataclasses import dataclass, field
from typing import Optional, List, Dict
from enum import Enum


class LayerType(Enum):
    """层类型"""
    TOP = "TOP"
    BOTTOM = "BOTTOM"
    UNKNOWN = "UNKNOWN"


class MountType(Enum):
    """安装方式"""
    SMT = "SMT"
    THT = "人工插件"


class ComponentType(Enum):
    """组件类型"""
    RESISTOR = "电阻"
    CAPACITOR = "电容"
    INDUCTOR = "电感"
    DIODE = "二极管"
    UNKNOWN = "未知"


@dataclass
class ComponentSpec:
    """组件规格"""
    raw_text: str
    value: Optional[str] = None
    package: Optional[str] = None
    tolerance: Optional[str] = None
    power: Optional[str] = None
    voltage: Optional[str] = None
    temp_coefficient: Optional[str] = None
    extras: Dict[str, str] = field(default_factory=dict)
    
    def to_display_string(self) -> str:
        """转换为显示字符串"""
        parts = [
            self.value,
            self.package,
            self.tolerance,
            self.power or self.voltage,
            self.temp_coefficient
        ]
        return " ".join([p for p in parts if p])


@dataclass
class DesignatorItem:
    """位号项"""
    name: str
    layer: LayerType = LayerType.UNKNOWN
    
    @property
    def is_top(self) -> bool:
        return self.layer == LayerType.TOP
    
    @property
    def is_bottom(self) -> bool:
        return self.layer == LayerType.BOTTOM


@dataclass
class BOMRow:
    """BOM行数据"""
    row_number: int
    sequence: Optional[str] = None
    designators: List[DesignatorItem] = field(default_factory=list)
    model: Optional[str] = None
    description: Optional[str] = None
    specification: Optional[str] = None
    package: Optional[str] = None
    quantity: Optional[int] = None
    remark: Optional[str] = None
    
    # 处理后的数据
    processed_spec: Optional[str] = None
    top_designators: str = ""
    bottom_designators: str = ""
    
    @property
    def designator_count(self) -> int:
        return len(self.designators)
    
    @property
    def quantity_mismatch(self) -> bool:
        """检查数量是否匹配"""
        if self.quantity is None:
            return False
        return self.designator_count != self.quantity


@dataclass
class ProcessingResult:
    """处理结果"""
    success: bool
    message: str = ""
    rows_processed: int = 0
    errors: List[str] = field(default_factory=list)