"""
组件处理器基类 - 策略模式
"""
from abc import ABC, abstractmethod
from typing import Optional
from models import ComponentSpec, ComponentType


class ComponentHandler(ABC):
    """组件处理器基类"""
    
    component_type: ComponentType = ComponentType.UNKNOWN
    
    @abstractmethod
    def can_handle(self, description: str) -> bool:
        """判断是否能处理该描述"""
        pass
    
    @abstractmethod
    def process(self, text: str) -> ComponentSpec:
        """处理规格文本"""
        pass
    
    @abstractmethod
    def format_output(self, spec: ComponentSpec) -> str:
        """格式化输出"""
        pass


class HandlerRegistry:
    """处理器注册表"""
    
    def __init__(self):
        self._handlers: list[ComponentHandler] = []
    
    def register(self, handler: ComponentHandler) -> 'HandlerRegistry':
        """注册处理器"""
        self._handlers.append(handler)
        return self
    
    def unregister(self, handler_type: type) -> 'HandlerRegistry':
        """注销处理器"""
        self._handlers = [h for h in self._handlers if not isinstance(h, handler_type)]
        return self
    
    def get_handler(self, description: str) -> Optional[ComponentHandler]:
        """根据描述获取合适的处理器"""
        for handler in self._handlers:
            if handler.can_handle(description):
                return handler
        return None
    
    def process(self, text: str, description: str) -> str:
        """处理文本"""
        handler = self.get_handler(description)
        if not handler:
            return text
        
        spec = handler.process(text)
        return handler.format_output(spec)