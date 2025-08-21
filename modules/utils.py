"""
工具函数模块
包含各种辅助功能函数
"""

import os
import sys
import json
import logging
import hashlib
from typing import Any, Dict, List, Optional, Union
from datetime import datetime

logger = logging.getLogger(__name__)

def ensure_directory(directory_path: str) -> bool:
    """
    确保目录存在，如果不存在则创建
    
    Args:
        directory_path: 目录路径
        
    Returns:
        是否成功创建或已存在
    """
    try:
        if not os.path.exists(directory_path):
            os.makedirs(directory_path, exist_ok=True)
            logger.info(f"创建目录: {directory_path}")
        return True
    except Exception as e:
        logger.error(f"创建目录失败: {directory_path}, 错误: {str(e)}")
        return False

def get_file_hash(file_path: str, hash_algorithm: str = 'md5') -> Optional[str]:
    """
    计算文件哈希值
    
    Args:
        file_path: 文件路径
        hash_algorithm: 哈希算法 (md5, sha1, sha256)
        
    Returns:
        文件哈希值或None
    """
    try:
        hash_func = getattr(hashlib, hash_algorithm)()
        
        with open(file_path, 'rb') as f:
            for chunk in iter(lambda: f.read(4096), b""):
                hash_func.update(chunk)
        
        return hash_func.hexdigest()
    except Exception as e:
        logger.error(f"计算文件哈希失败: {file_path}, 错误: {str(e)}")
        return None

def format_file_size(size_bytes: int) -> str:
    """
    格式化文件大小为可读字符串
    
    Args:
        size_bytes: 字节数
        
    Returns:
        格式化的大小字符串
    """
    if size_bytes == 0:
        return "0 B"
    
    size_names = ["B", "KB", "MB", "GB", "TB"]
    size = float(size_bytes)
    i = 0
    
    while size >= 1024.0 and i < len(size_names) - 1:
        size /= 1024.0
        i += 1
    
    return f"{size:.1f} {size_names[i]}"

def safe_json_load(json_string: str, default: Any = None) -> Any:
    """
    安全的JSON解析
    
    Args:
        json_string: JSON字符串
        default: 解析失败时的默认值
        
    Returns:
        解析结果或默认值
    """
    try:
        return json.loads(json_string)
    except (json.JSONDecodeError, TypeError) as e:
        logger.warning(f"JSON解析失败: {str(e)}")
        return default

def safe_json_dump(obj: Any, ensure_ascii: bool = False, indent: int = 2) -> str:
    """
    安全的JSON序列化
    
    Args:
        obj: 要序列化的对象
        ensure_ascii: 是否确保ASCII编码
        indent: 缩进空格数
        
    Returns:
        JSON字符串
    """
    try:
        return json.dumps(obj, ensure_ascii=ensure_ascii, indent=indent)
    except (TypeError, ValueError) as e:
        logger.error(f"JSON序列化失败: {str(e)}")
        return "{}"

def truncate_string(text: str, max_length: int = 100, suffix: str = "...") -> str:
    """
    截断字符串
    
    Args:
        text: 原始文本
        max_length: 最大长度
        suffix: 后缀
        
    Returns:
        截断后的文本
    """
    if len(text) <= max_length:
        return text
    
    return text[:max_length - len(suffix)] + suffix

def clean_filename(filename: str, replacement: str = "_") -> str:
    """
    清理文件名，移除不允许的字符
    
    Args:
        filename: 原始文件名
        replacement: 替换字符
        
    Returns:
        清理后的文件名
    """
    import re
    
    # Windows不允许的字符
    invalid_chars = r'[<>:"/\\|?*]'
    
    # 替换无效字符
    clean_name = re.sub(invalid_chars, replacement, filename)
    
    # 移除前后空格和点
    clean_name = clean_name.strip('. ')
    
    # 如果文件名为空，使用默认名称
    if not clean_name:
        clean_name = "untitled"
    
    return clean_name

def get_timestamp(format_string: str = "%Y%m%d_%H%M%S") -> str:
    """
    获取格式化的时间戳
    
    Args:
        format_string: 时间格式字符串
        
    Returns:
        格式化的时间戳
    """
    return datetime.now().strftime(format_string)

def validate_word_content(content: str) -> Dict[str, Any]:
    """
    验证Word文档内容
    
    Args:
        content: 文档内容
        
    Returns:
        验证结果字典
    """
    result = {
        'is_valid': True,
        'warnings': [],
        'stats': {}
    }
    
    # 基本统计
    result['stats']['char_count'] = len(content)
    result['stats']['word_count'] = len(content.split())
    result['stats']['line_count'] = len(content.splitlines())
    
    # 检查内容长度
    if len(content) == 0:
        result['is_valid'] = False
        result['warnings'].append("文档内容为空")
    elif len(content) < 10:
        result['warnings'].append("文档内容过短，可能无法有效分析")
    elif len(content) > 50000:
        result['warnings'].append("文档内容过长，处理可能较慢")
    
    # 检查是否包含表格标志
    table_indicators = ['|', '\t', ':', '：']
    has_table_indicators = any(indicator in content for indicator in table_indicators)
    result['stats']['has_table_indicators'] = has_table_indicators
    
    # 检查是否包含列表标志
    list_indicators = ['•', '-', '*', '1.', '2.', '3.']
    has_list_indicators = any(content.strip().startswith(indicator) for indicator in list_indicators)
    result['stats']['has_list_indicators'] = has_list_indicators
    
    return result

def validate_table_data(table_data: Dict) -> Dict[str, Any]:
    """
    验证表格数据
    
    Args:
        table_data: 表格数据
        
    Returns:
        验证结果字典
    """
    result = {
        'is_valid': True,
        'warnings': [],
        'stats': {}
    }
    
    # 检查基本结构
    if not isinstance(table_data, dict):
        result['is_valid'] = False
        result['warnings'].append("表格数据必须是字典格式")
        return result
    
    if 'columns' not in table_data or 'rows' not in table_data:
        result['is_valid'] = False
        result['warnings'].append("表格数据缺少columns或rows字段")
        return result
    
    columns = table_data['columns']
    rows = table_data['rows']
    
    # 检查列信息
    if not isinstance(columns, list):
        result['is_valid'] = False
        result['warnings'].append("columns必须是列表格式")
        return result
    
    if len(columns) == 0:
        result['is_valid'] = False
        result['warnings'].append("至少需要一个列")
        return result
    
    # 检查行数据
    if not isinstance(rows, list):
        result['is_valid'] = False
        result['warnings'].append("rows必须是列表格式")
        return result
    
    # 统计信息
    result['stats']['column_count'] = len(columns)
    result['stats']['row_count'] = len(rows)
    
    # 检查行数据一致性
    for i, row in enumerate(rows):
        if not isinstance(row, list):
            result['warnings'].append(f"第{i+1}行数据格式不正确")
            continue
        
        if len(row) != len(columns):
            result['warnings'].append(f"第{i+1}行数据列数不匹配，期望{len(columns)}列，实际{len(row)}列")
    
    # 检查列名重复
    if len(set(columns)) != len(columns):
        result['warnings'].append("存在重复的列名")
    
    # 检查空列名
    empty_columns = [i for i, col in enumerate(columns) if not str(col).strip()]
    if empty_columns:
        result['warnings'].append(f"存在空列名：第{empty_columns}列")
    
    return result

def extract_json_from_text(text: str) -> Optional[Dict]:
    """
    从文本中提取JSON内容
    
    Args:
        text: 包含JSON的文本
        
    Returns:
        提取的JSON对象或None
    """
    import re
    
    try:
        # 尝试直接解析整个文本
        return json.loads(text)
    except json.JSONDecodeError:
        pass
    
    # 尝试从markdown代码块中提取
    json_pattern = r'```json\s*(.*?)\s*```'
    json_match = re.search(json_pattern, text, re.DOTALL)
    
    if json_match:
        try:
            return json.loads(json_match.group(1))
        except json.JSONDecodeError:
            pass
    
    # 尝试查找花括号包围的JSON
    brace_pattern = r'\{.*\}'
    brace_match = re.search(brace_pattern, text, re.DOTALL)
    
    if brace_match:
        try:
            return json.loads(brace_match.group())
        except json.JSONDecodeError:
            pass
    
    return None

def setup_logging(log_file: str = "app.log", log_level: str = "INFO") -> None:
    """
    设置日志配置
    
    Args:
        log_file: 日志文件路径
        log_level: 日志级别
    """
    log_format = '%(asctime)s - %(name)s - %(levelname)s - %(message)s'
    
    # 确保日志目录存在
    log_dir = os.path.dirname(log_file)
    if log_dir:
        ensure_directory(log_dir)
    
    # 配置日志
    logging.basicConfig(
        level=getattr(logging, log_level.upper()),
        format=log_format,
        handlers=[
            logging.FileHandler(log_file, encoding='utf-8'),
            logging.StreamHandler(sys.stdout)
        ]
    )

def get_resource_path(relative_path: str) -> str:
    """
    获取资源文件路径（支持PyInstaller打包）
    
    Args:
        relative_path: 相对路径
        
    Returns:
        实际文件路径
    """
    try:
        # PyInstaller创建临时文件夹，并将路径存储在_MEIPASS中
        base_path = sys._MEIPASS
    except AttributeError:
        # 如果不是打包环境，使用当前目录
        base_path = os.path.abspath(".")
    
    return os.path.join(base_path, relative_path)

def is_running_as_exe() -> bool:
    """
    检查是否作为exe文件运行
    
    Returns:
        是否为exe文件
    """
    return hasattr(sys, '_MEIPASS')

class ProgressCallback:
    """进度回调类"""
    
    def __init__(self, callback_func=None):
        self.callback_func = callback_func
        self.current = 0
        self.total = 100
    
    def set_total(self, total: int):
        """设置总进度"""
        self.total = total
    
    def update(self, increment: int = 1):
        """更新进度"""
        self.current += increment
        if self.callback_func:
            self.callback_func(min(self.current / self.total * 100, 100))
    
    def set_progress(self, progress: float):
        """直接设置进度百分比"""
        if self.callback_func:
            self.callback_func(min(max(progress, 0), 100))