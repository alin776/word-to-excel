"""
Word文档读取模块
负责读取和解析Word文档内容
"""

import os
import logging
from typing import Dict, List, Optional, Tuple
from docx import Document
from docx.document import Document as DocumentType
from docx.table import Table
from docx.text.paragraph import Paragraph

logger = logging.getLogger(__name__)

class WordReader:
    """Word文档读取器"""
    
    def __init__(self):
        self.supported_formats = ['.docx', '.doc']
        
    def is_supported_format(self, file_path: str) -> bool:
        """检查文件格式是否支持"""
        _, ext = os.path.splitext(file_path.lower())
        return ext in self.supported_formats
    
    def read_document(self, file_path: str) -> Dict:
        """
        读取Word文档
        
        Args:
            file_path: 文档路径
            
        Returns:
            包含文档内容的字典
        """
        try:
            if not os.path.exists(file_path):
                raise FileNotFoundError(f"文件不存在: {file_path}")
            
            if not self.is_supported_format(file_path):
                raise ValueError(f"不支持的文件格式: {file_path}")
            
            # 读取文档
            doc = Document(file_path)
            
            # 提取文档信息
            document_info = {
                'file_path': file_path,
                'file_name': os.path.basename(file_path),
                'paragraphs': self._extract_paragraphs(doc),
                'tables': self._extract_tables(doc),
                'full_text': self._extract_full_text(doc),
                'structure': self._analyze_structure(doc),
                'metadata': self._extract_metadata(doc)
            }
            
            logger.info(f"成功读取Word文档: {file_path}")
            return document_info
            
        except Exception as e:
            logger.error(f"读取Word文档失败: {str(e)}")
            raise
    
    def _extract_paragraphs(self, doc: DocumentType) -> List[Dict]:
        """提取段落内容"""
        paragraphs = []
        
        for i, para in enumerate(doc.paragraphs):
            if para.text.strip():  # 只保留非空段落
                clean_text = self._clean_text(para.text.strip())
                paragraph_info = {
                    'index': i,
                    'text': clean_text,
                    'style': para.style.name if para.style else 'Normal',
                    'is_heading': para.style.name.startswith('Heading') if para.style else False,
                    'level': self._get_heading_level(para)
                }
                paragraphs.append(paragraph_info)
        
        return paragraphs
    
    def _extract_tables(self, doc: DocumentType) -> List[Dict]:
        """提取表格内容"""
        tables = []
        
        for i, table in enumerate(doc.tables):
            table_data = {
                'index': i,
                'rows': [],
                'row_count': len(table.rows),
                'col_count': len(table.columns) if table.rows else 0
            }
            
            for row_idx, row in enumerate(table.rows):
                row_data = []
                for cell in row.cells:
                    clean_cell_text = self._clean_text(cell.text.strip())
                    row_data.append(clean_cell_text)
                table_data['rows'].append(row_data)
            
            tables.append(table_data)
        
        return tables
    
    def _extract_full_text(self, doc: DocumentType) -> str:
        """提取文档全文"""
        full_text = []
        
        # 添加段落文本
        for para in doc.paragraphs:
            if para.text.strip():
                # 清理特殊字符
                clean_text = self._clean_text(para.text.strip())
                if clean_text:
                    full_text.append(clean_text)
        
        # 添加表格文本
        for table in doc.tables:
            for row in table.rows:
                row_text = []
                for cell in row.cells:
                    if cell.text.strip():
                        clean_text = self._clean_text(cell.text.strip())
                        if clean_text:
                            row_text.append(clean_text)
                if row_text:
                    full_text.append(' | '.join(row_text))
        
        return '\n'.join(full_text)
    
    def _clean_text(self, text: str) -> str:
        """清理文本中的特殊字符"""
        # 替换常见的特殊字符为ASCII字符
        replacements = {
            '\u2022': '* ',  # 项目符号
            '\u2013': '-',   # 短横线
            '\u2014': '--',  # 长横线
            '\u2018': "'",   # 左单引号
            '\u2019': "'",   # 右单引号
            '\u201c': '"',   # 左双引号
            '\u201d': '"',   # 右双引号
            '\xa0': ' ',     # 不间断空格
            '\u00a0': ' ',   # 不间断空格
            '\u2026': '...', # 省略号
        }
        
        for unicode_char, replacement in replacements.items():
            text = text.replace(unicode_char, replacement)
        
        # 移除其他非ASCII字符但保留中文
        try:
            # 尝试编码为gbk，如果失败则移除问题字符
            text.encode('gbk')
        except UnicodeEncodeError:
            # 保留中文和基本ASCII字符
            cleaned_chars = []
            for char in text:
                try:
                    char.encode('gbk')
                    cleaned_chars.append(char)
                except UnicodeEncodeError:
                    # 替换为空格或跳过
                    if ord(char) > 127:  # 非ASCII字符
                        cleaned_chars.append(' ')
                    else:
                        cleaned_chars.append(char)
            text = ''.join(cleaned_chars)
        
        return text
    
    def _analyze_structure(self, doc: DocumentType) -> Dict:
        """分析文档结构"""
        structure = {
            'total_paragraphs': len([p for p in doc.paragraphs if p.text.strip()]),
            'total_tables': len(doc.tables),
            'headings': [],
            'has_lists': False,
            'estimated_data_sections': []
        }
        
        # 分析标题
        for para in doc.paragraphs:
            if para.style and para.style.name.startswith('Heading'):
                structure['headings'].append({
                    'text': para.text.strip(),
                    'level': self._get_heading_level(para),
                    'style': para.style.name
                })
        
        # 检测列表
        for para in doc.paragraphs:
            text = para.text.strip()
            if text and (text.startswith('•') or text.startswith('-') or 
                        text.startswith('*') or any(text.startswith(f'{i}.') for i in range(1, 10))):
                structure['has_lists'] = True
                break
        
        # 估计数据段落
        for i, para in enumerate(doc.paragraphs):
            text = para.text.strip()
            if text and ':' in text and len(text.split(':')) > 1:
                structure['estimated_data_sections'].append({
                    'index': i,
                    'text': text[:100] + '...' if len(text) > 100 else text
                })
        
        return structure
    
    def _extract_metadata(self, doc: DocumentType) -> Dict:
        """提取文档元数据"""
        core_props = doc.core_properties
        
        metadata = {
            'title': core_props.title or '',
            'author': core_props.author or '',
            'subject': core_props.subject or '',
            'created': core_props.created.isoformat() if core_props.created else '',
            'modified': core_props.modified.isoformat() if core_props.modified else '',
            'keywords': core_props.keywords or '',
            'comments': core_props.comments or ''
        }
        
        return metadata
    
    def _get_heading_level(self, para: Paragraph) -> int:
        """获取标题级别"""
        if para.style and para.style.name.startswith('Heading'):
            try:
                level = int(para.style.name.replace('Heading ', ''))
                return level
            except ValueError:
                return 0
        return 0
    
    def get_document_summary(self, document_info: Dict) -> str:
        """生成文档摘要"""
        summary_parts = []
        
        # 基本信息
        summary_parts.append(f"文档名称: {document_info['file_name']}")
        summary_parts.append(f"段落数量: {document_info['structure']['total_paragraphs']}")
        summary_parts.append(f"表格数量: {document_info['structure']['total_tables']}")
        
        # 标题信息
        if document_info['structure']['headings']:
            summary_parts.append(f"包含 {len(document_info['structure']['headings'])} 个标题")
        
        # 内容预览
        full_text = document_info['full_text']
        if len(full_text) > 200:
            preview = full_text[:200] + "..."
        else:
            preview = full_text
        
        summary_parts.append(f"内容预览: {preview}")
        
        return '\n'.join(summary_parts)