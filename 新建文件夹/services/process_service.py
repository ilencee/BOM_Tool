"""
BOM处理服务
"""
import re
from typing import Optional, List, Dict, Any, Callable
from models import BOMRow, ProcessingResult, DesignatorItem, LayerType
from extractors import LayerExtractor
from handlers import HandlerRegistry, default_registry
from config import config


class BOMProcessor:
    """BOM处理器"""
    
    def __init__(self, 
                 handler_registry: Optional[HandlerRegistry] = None,
                 layer_file: Optional[str] = None):
        self.registry = handler_registry or default_registry
        self.layer_extractor = LayerExtractor()
        
        if layer_file:
            self.layer_extractor.load_from_excel(layer_file)
        
        # 文本清理映射
        self.replace_map = str.maketrans({
            '，': ' ', ',': ' ', '/': ' ', '\\': ' ', '、': ' ', '％': '%',
        })
    
    def clean_text(self, text: str) -> str:
        """清理文本"""
        if not text:
            return ""
        return str(text).translate(self.replace_map)
    
    def parse_row(self, row_data: Dict[str, Any]) -> BOMRow:
        """解析行数据为BOMRow"""
        row = BOMRow(row_number=row_data['_row'])
        
        # 基础字段
        row.sequence = str(row_data.get('序号', ''))
        row.model = str(row_data.get('型号', ''))
        row.description = str(row_data.get('描述', ''))
        row.specification = str(row_data.get('规格', ''))
        row.package = str(row_data.get('封装', ''))
        row.remark = str(row_data.get('备注', ''))
        
        # 数量
        qty = row_data.get('数量')
        if qty is not None:
            try:
                row.quantity = int(qty)
            except (ValueError, TypeError):
                row.quantity = None
        
        # 位号处理
        designator_text = row_data.get('位号', '')
        if designator_text:
            # 清理并提取
            cleaned = self.clean_text(designator_text)
            row.designators = self.layer_extractor.extract_designators(cleaned)
            row.top_designators, row.bottom_designators, _ = \
                self.layer_extractor.classify_designators(cleaned)
        
        return row
    
    def process_specification(self, row: BOMRow) -> str:
        """处理规格"""
        if not row.specification or not row.description:
            return row.specification or ""
        
        cleaned = self.clean_text(row.specification)
        #print(f"处理规格: {cleaned}")
        return self.registry.process(cleaned, row.description)
    
    def validate_quantity(self, row: BOMRow) -> Optional[str]:
        """验证数量"""
        if row.quantity_mismatch:
            return f"行{row.row_number}: 数量不匹配 (BOM:{row.quantity} vs 位号:{row.designator_count})"
        return None
    
    def process_rows(self, rows_data: List[Dict[str, Any]]) -> List[BOMRow]:
        """处理多行数据"""
        results = []
        
        for row_data in rows_data:
            try:
                row = self.parse_row(row_data)
                #print(row)
                row.processed_spec = self.process_specification(row)
                results.append(row)
            except Exception as e:
                # 记录错误但继续处理
                print(f"处理行 {row_data.get('_row', '?')} 失败: {e}")
        
        return results


class ProcessingPipeline:
    """处理管道 - 支持链式处理"""
    
    def __init__(self):
        self.steps: List[Callable] = []
        self.error_handlers: List[Callable] = []
    
    def add_step(self, step: Callable) -> 'ProcessingPipeline':
        self.steps.append(step)
        return self
    
    def on_error(self, handler: Callable) -> 'ProcessingPipeline':
        self.error_handlers.append(handler)
        return self
    
    def execute(self, data: Any) -> Any:
        """执行管道"""
        result = data
        
        for step in self.steps:
            try:
                result = step(result)
            except Exception as e:
                for handler in self.error_handlers:
                    handler(e, result)
                raise
        
        return result