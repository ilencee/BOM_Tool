"""
处理器模块
"""
from .base import ComponentHandler, HandlerRegistry
from .resistor import ResistorHandler
from .capacitor import CapacitorHandler

__all__ = [
    'ComponentHandler',
    'HandlerRegistry',
    'ResistorHandler',
    'CapacitorHandler',
]

# 默认注册表
default_registry = HandlerRegistry()
default_registry.register(ResistorHandler()).register(CapacitorHandler())