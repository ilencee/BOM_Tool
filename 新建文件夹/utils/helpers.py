"""
工具函数集合
"""
import os
import re
from typing import Any, List, Dict, Optional, Union


def safe_int(value: Any, default: Optional[int] = None) -> Optional[int]:
    """
    安全转换为整数
    
    Args:
        value: 待转换值
        default: 转换失败时的默认值
    
    Returns:
        整数或默认值
    """
    if value is None:
        return default
    try:
        # 处理字符串，去除空格
        if isinstance(value, str):
            value = value.strip()
        return int(float(value))
    except (ValueError, TypeError):
        return default


def safe_float(value: Any, default: Optional[float] = None) -> Optional[float]:
    """
    安全转换为浮点数
    
    Args:
        value: 待转换值
        default: 转换失败时的默认值
    
    Returns:
        浮点数或默认值
    """
    if value is None:
        return default
    try:
        if isinstance(value, str):
            value = value.strip().replace(',', '')
        return float(value)
    except (ValueError, TypeError):
        return default


def normalize_path(path: str) -> str:
    """
    标准化路径（处理用户目录、分隔符等）
    
    Args:
        path: 原始路径
    
    Returns:
        标准化后的绝对路径
    """
    # 展开用户目录 (~)
    expanded = os.path.expanduser(path)
    # 展开环境变量
    expanded = os.path.expandvars(expanded)
    # 转为绝对路径
    absolute = os.path.abspath(expanded)
    # 统一分隔符
    normalized = os.path.normpath(absolute)
    return normalized


def ensure_dir(path: str) -> str:
    """
    确保目录存在（自动创建）
    
    Args:
        path: 文件或目录路径
    
    Returns:
        原始路径
    """
    dir_path = os.path.dirname(path)
    if dir_path and not os.path.exists(dir_path):
        os.makedirs(dir_path, exist_ok=True)
    return path


def chunk_list(lst: List[Any], chunk_size: int) -> List[List[Any]]:
    """
    将列表分块
    
    Args:
        lst: 原始列表
        chunk_size: 每块大小
    
    Returns:
        分块后的列表
    """
    if chunk_size <= 0:
        return [lst]
    return [lst[i:i + chunk_size] for i in range(0, len(lst), chunk_size)]


def deduplicate_preserve_order(lst: List[Any]) -> List[Any]:
    """
    去重并保持原始顺序
    
    Args:
        lst: 原始列表
    
    Returns:
        去重后的列表
    """
    seen = set()
    result = []
    for item in lst:
        if item not in seen:
            seen.add(item)
            result.append(item)
    return result


def truncate_string(text: str, max_length: int, suffix: str = "...") -> str:
    """
    截断字符串
    
    Args:
        text: 原始文本
        max_length: 最大长度
        suffix: 截断后缀
    
    Returns:
        截断后的文本
    """
    if not text or len(text) <= max_length:
        return text
    return text[:max_length - len(suffix)] + suffix


class TextCleaner:
    """
    文本清理器 - 统一处理文本清理逻辑
    """
    
    # 默认替换映射
    DEFAULT_MAP = {
        '，': ' ',    # 中文逗号
        ',': ' ',     # 英文逗号
        '/': ' ',     # 斜杠
        '\\': ' ',    # 反斜杠
        '、': ' ',     # 顿号
        '％': '%',    # 全角百分号
        '\n': ' ',    # 换行
        '\t': ' ',    # 制表符
        '\r': ' ',    # 回车
        ';': ' ',     # 分号
        '|': ' ',     # 竖线
    }
    
    def __init__(self, custom_map: Optional[Dict[str, str]] = None, 
                 remove_extra_spaces: bool = True,
                 uppercase: bool = False):
        """
        初始化清理器
        
        Args:
            custom_map: 自定义替换映射
            remove_extra_spaces: 是否移除多余空格
            uppercase: 是否转为大写
        """
        self.trans_map = str.maketrans(custom_map or self.DEFAULT_MAP)
        self.remove_extra_spaces = remove_extra_spaces
        self.uppercase = uppercase
    
    def clean(self, text: Any) -> str:
        """
        清理文本
        
        Args:
            text: 待清理文本
        
        Returns:
            清理后的文本
        """
        if text is None:
            return ""
        
        # 转为字符串
        result = str(text)
        
        # 应用替换映射
        result = result.translate(self.trans_map)
        
        # 移除多余空格
        if self.remove_extra_spaces:
            result = re.sub(r'\s+', ' ', result)
        
        # 转大写
        if self.uppercase:
            result = result.upper()
        
        # 去除首尾空格
        return result.strip()
    
    def clean_list(self, texts: List[Any], delimiter: str = ',') -> str:
        """
        清理列表并拼接为字符串
        
        Args:
            texts: 文本列表
            delimiter: 分隔符
        
        Returns:
            拼接后的字符串
        """
        cleaned = [self.clean(t) for t in texts if t is not None]
        cleaned = [c for c in cleaned if c]  # 移除空字符串
        return delimiter.join(cleaned)
    
    def split_clean(self, text: str, delimiters: Optional[List[str]] = None) -> List[str]:
        """
        分割并清理文本
        
        Args:
            text: 待分割文本
            delimiters: 分隔符列表（默认：逗号、空格）
        
        Returns:
            清理后的子串列表
        """
        if not text:
            return []
        
        delimiters = delimiters or [',', ' ', ';', '|']
        
        # 统一替换所有分隔符为逗号
        temp = str(text)
        for d in delimiters[1:]:
            temp = temp.replace(d, delimiters[0])
        
        # 分割并清理
        parts = temp.split(delimiters[0])
        cleaned = [self.clean(p) for p in parts]
        return [c for c in cleaned if c]  # 移除空字符串


class RegexHelper:
    """
    正则表达式辅助类
    """
    
    @staticmethod
    def extract_first(pattern: Union[str, re.Pattern], text: str, 
                      group: int = 0, default: Any = None) -> Any:
        """
        提取第一个匹配项
        
        Args:
            pattern: 正则模式
            text: 目标文本
            group: 捕获组索引
            default: 默认值
        
        Returns:
            匹配结果或默认值
        """
        if not text:
            return default
        
        if isinstance(pattern, str):
            pattern = re.compile(pattern)
        
        match = pattern.search(str(text))
        if match:
            return match.group(group)
        return default
    
    @staticmethod
    def extract_all(pattern: Union[str, re.Pattern], text: str, 
                    group: int = 0) -> List[str]:
        """
        提取所有匹配项
        
        Args:
            pattern: 正则模式
            text: 目标文本
            group: 捕获组索引
        
        Returns:
            匹配结果列表
        """
        if not text:
            return []
        
        if isinstance(pattern, str):
            pattern = re.compile(pattern)
        
        return [m.group(group) for m in pattern.finditer(str(text))]
    
    @staticmethod
    def replace_many(text: str, replacements: Dict[str, str]) -> str:
        """
        批量替换
        
        Args:
            text: 原始文本
            replacements: 替换映射
        
        Returns:
            替换后的文本
        """
        result = text
        for old, new in replacements.items():
            result = result.replace(old, new)
        return result


class FileHelper:
    """
    文件操作辅助类
    """
    
    @staticmethod
    def get_file_size(path: str) -> Optional[int]:
        """
        获取文件大小（字节）
        
        Args:
            path: 文件路径
        
        Returns:
            文件大小或None
        """
        try:
            return os.path.getsize(path)
        except (OSError, FileNotFoundError):
            return None
    
    @staticmethod
    def get_file_extension(path: str) -> str:
        """
        获取文件扩展名（小写，带点）
        
        Args:
            path: 文件路径
        
        Returns:
            扩展名
        """
        ext = os.path.splitext(path)[1]
        return ext.lower()
    
    @staticmethod
    def generate_timestamp_filename(original_path: str, suffix: str = "") -> str:
        """
        生成带时间戳的文件名
        
        Args:
            original_path: 原始路径
            suffix: 附加后缀
        
        Returns:
            新路径
        """
        from datetime import datetime
        
        base, ext = os.path.splitext(original_path)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        
        if suffix:
            return f"{base}_{timestamp}_{suffix}{ext}"
        return f"{base}_{timestamp}{ext}"
    
    @staticmethod
    def safe_delete(path: str) -> bool:
        """
        安全删除文件
        
        Args:
            path: 文件路径
        
        Returns:
            是否成功
        """
        try:
            if os.path.exists(path):
                os.remove(path)
                return True
            return False
        except (OSError, PermissionError):
            return False


class ValidationHelper:
    """
    验证辅助类
    """
    
    @staticmethod
    def is_valid_file_path(path: str, extensions: Optional[List[str]] = None) -> bool:
        """
        验证文件路径是否有效
        
        Args:
            path: 文件路径
            extensions: 允许的扩展名列表（如 ['.xlsx', '.xls']）
        
        Returns:
            是否有效
        """
        if not path or not isinstance(path, str):
            return False
        
        # 检查非法字符
        invalid_chars = '<>"|?*'
        if any(c in path for c in invalid_chars):
            return False
        
        # 检查扩展名
        if extensions:
            ext = FileHelper.get_file_extension(path)
            if ext not in [e.lower() for e in extensions]:
                return False
        
        return True
    
    @staticmethod
    def is_numeric(value: Any, allow_negative: bool = True) -> bool:
        """
        检查是否为数值
        
        Args:
            value: 待检查值
            allow_negative: 是否允许负数
        
        Returns:
            是否为数值
        """
        num = safe_float(value)
        if num is None:
            return False
        if not allow_negative and num < 0:
            return False
        return True