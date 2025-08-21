"""
Excel表格生成模块
负责根据AI处理结果生成Excel文件
"""

import os
import logging
from typing import Dict, List, Optional, Any
from datetime import datetime
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter

from config import EXCEL_STYLE_CONFIG

logger = logging.getLogger(__name__)

class ExcelGenerator:
    """Excel表格生成器"""
    
    def __init__(self):
        self.style_config = EXCEL_STYLE_CONFIG
        
    def generate_excel(self, table_data: Dict, output_path: str, 
                      sheet_name: str = "数据表格", custom_styles: Dict = None) -> bool:
        """
        生成Excel文件
        
        Args:
            table_data: 表格数据，包含columns和rows
            output_path: 输出文件路径
            sheet_name: 工作表名称
            
        Returns:
            是否生成成功
        """
        try:
            # 验证数据
            if not self._validate_table_data(table_data):
                raise ValueError("表格数据格式不正确")
            
            # 创建工作簿
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = sheet_name
            
            columns = table_data['columns']
            rows = table_data['rows']
            
            # 写入表头
            self._write_headers(worksheet, columns)
            
            # 写入数据行
            self._write_data_rows(worksheet, rows)
            
            # 应用样式
            self._apply_styles(worksheet, len(columns), len(rows), custom_styles)
            
            # 自动调整列宽
            self._auto_adjust_column_width(worksheet)
            
            # 确保输出目录存在
            os.makedirs(os.path.dirname(output_path), exist_ok=True)
            
            # 保存文件
            workbook.save(output_path)
            workbook.close()
            
            logger.info(f"成功生成Excel文件: {output_path}")
            return True
            
        except Exception as e:
            logger.error(f"生成Excel文件失败: {str(e)}")
            return False
    
    def update_excel(self, existing_path: str, table_data: Dict, 
                    sheet_name: str = "数据表格") -> bool:
        """
        更新现有Excel文件
        
        Args:
            existing_path: 现有文件路径
            table_data: 新的表格数据
            sheet_name: 工作表名称
            
        Returns:
            是否更新成功
        """
        try:
            if os.path.exists(existing_path):
                # 备份现有文件
                backup_path = self._create_backup(existing_path)
                logger.info(f"已备份原文件到: {backup_path}")
            
            # 生成新文件（覆盖原文件）
            return self.generate_excel(table_data, existing_path, sheet_name)
            
        except Exception as e:
            logger.error(f"更新Excel文件失败: {str(e)}")
            return False
    
    def create_multiple_sheets(self, sheets_data: List[Dict], output_path: str) -> bool:
        """
        创建包含多个工作表的Excel文件
        
        Args:
            sheets_data: 工作表数据列表，每个包含name和table_data
            output_path: 输出文件路径
            
        Returns:
            是否创建成功
        """
        try:
            workbook = Workbook()
            
            # 删除默认工作表
            default_sheet = workbook.active
            workbook.remove(default_sheet)
            
            # 创建工作表
            for sheet_info in sheets_data:
                sheet_name = sheet_info.get('name', 'Sheet')
                table_data = sheet_info.get('table_data')
                
                if not self._validate_table_data(table_data):
                    logger.warning(f"跳过无效的工作表数据: {sheet_name}")
                    continue
                
                # 创建工作表
                worksheet = workbook.create_sheet(title=sheet_name)
                
                # 写入数据
                columns = table_data['columns']
                rows = table_data['rows']
                
                self._write_headers(worksheet, columns)
                self._write_data_rows(worksheet, rows)
                self._apply_styles(worksheet, len(columns), len(rows))
                self._auto_adjust_column_width(worksheet)
            
            # 确保输出目录存在
            os.makedirs(os.path.dirname(output_path), exist_ok=True)
            
            # 保存文件
            workbook.save(output_path)
            workbook.close()
            
            logger.info(f"成功生成多工作表Excel文件: {output_path}")
            return True
            
        except Exception as e:
            logger.error(f"生成多工作表Excel文件失败: {str(e)}")
            return False
    
    def _validate_table_data(self, table_data: Dict) -> bool:
        """验证表格数据格式"""
        if not isinstance(table_data, dict):
            return False
        
        if 'columns' not in table_data or 'rows' not in table_data:
            return False
        
        columns = table_data['columns']
        rows = table_data['rows']
        
        if not isinstance(columns, list) or not isinstance(rows, list):
            return False
        
        if len(columns) == 0:
            return False
        
        # 检查每行数据的列数是否匹配
        for row in rows:
            if not isinstance(row, list):
                return False
            if len(row) != len(columns):
                logger.warning(f"行数据列数不匹配: 期望{len(columns)}列，实际{len(row)}列")
        
        return True
    
    def _write_headers(self, worksheet, columns: List[str]):
        """写入表头"""
        for col_idx, column_name in enumerate(columns, 1):
            cell = worksheet.cell(row=1, column=col_idx)
            cell.value = str(column_name)
    
    def _write_data_rows(self, worksheet, rows: List[List]):
        """写入数据行"""
        for row_idx, row_data in enumerate(rows, 2):  # 从第2行开始
            for col_idx, cell_value in enumerate(row_data, 1):
                cell = worksheet.cell(row=row_idx, column=col_idx)
                
                # 处理不同数据类型
                if cell_value is None:
                    cell.value = ""
                elif isinstance(cell_value, (int, float)):
                    cell.value = cell_value
                else:
                    cell.value = str(cell_value)
    
    def _apply_styles(self, worksheet, col_count: int, row_count: int, custom_styles: Dict = None):
        """应用表格样式"""
        # 使用自定义样式或默认样式
        styles = custom_styles or self.style_config
        
        # 获取列对齐设置
        column_alignments = styles.get('column_alignments', {})
        
        try:
            # 表头样式
            header_font = Font(
                bold=styles['header_style']['font_bold'],
                color=styles['header_style']['font_color'].replace('#', ''),
                name='Arial',
                size=12
            )
            header_fill = PatternFill(
                start_color=styles['header_style']['bg_color'].replace('#', ''),
                end_color=styles['header_style']['bg_color'].replace('#', ''),
                fill_type='solid'
            )
            
            # 数据样式
            data_font = Font(
                color=styles['data_style']['font_color'].replace('#', ''),
                name='Arial',
                size=10
            )
            data_fill = PatternFill(
                start_color=styles['data_style']['bg_color'].replace('#', ''),
                end_color=styles['data_style']['bg_color'].replace('#', ''),
                fill_type='solid'
            )
            alternate_fill = PatternFill(
                start_color=styles['alternate_row_color'].replace('#', ''),
                end_color=styles['alternate_row_color'].replace('#', ''),
                fill_type='solid'
            )
            
            # 边框样式
            thin_border = Border(
                left=Side(style='thin', color='000000'),
                right=Side(style='thin', color='000000'),
                top=Side(style='thin', color='000000'),
                bottom=Side(style='thin', color='000000')
            )
            
            # 对齐方式
            header_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            data_alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
            
            # 应用表头样式
            for col in range(1, col_count + 1):
                cell = worksheet.cell(row=1, column=col)
                cell.font = header_font
                cell.fill = header_fill
                cell.border = thin_border
                cell.alignment = header_alignment
            
            # 应用数据行样式
            for row in range(2, row_count + 2):
                for col in range(1, col_count + 1):
                    cell = worksheet.cell(row=row, column=col)
                    cell.font = data_font
                    cell.border = thin_border
                    
                    # 获取列标题（用于匹配列对齐设置）
                    header_cell = worksheet.cell(row=1, column=col)
                    column_name = header_cell.value
                    
                    # 确定对齐方式
                    alignment_type = 'left'  # 默认左对齐
                    
                    # 检查是否有列级别的对齐设置
                    if column_alignments:
                        # 按列名匹配
                        if column_name in column_alignments:
                            alignment_type = column_alignments[column_name]
                        # 按列索引匹配（从0开始）
                        elif (col - 1) in column_alignments:
                            alignment_type = column_alignments[col - 1]
                    
                    # 应用对齐方式
                    if alignment_type == 'center':
                        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    elif alignment_type == 'right':
                        cell.alignment = Alignment(horizontal='right', vertical='center', wrap_text=True)
                    else:
                        cell.alignment = data_alignment  # 默认左对齐
                    
                    # 交替行颜色
                    if row % 2 == 0:
                        cell.fill = alternate_fill
                    else:
                        cell.fill = data_fill
            
            # 冻结首行
            worksheet.freeze_panes = 'A2'
            
            logger.info("成功应用Excel样式")
            
        except Exception as e:
            logger.error(f"应用样式失败: {str(e)}")
            # 如果样式应用失败，至少确保有基本边框
            self._apply_basic_styles(worksheet, col_count, row_count)
    
    def _apply_basic_styles(self, worksheet, col_count: int, row_count: int):
        """应用基础样式（备用方法）"""
        try:
            # 基础边框
            thin_border = Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
            
            # 应用到所有单元格
            for row in range(1, row_count + 2):
                for col in range(1, col_count + 1):
                    cell = worksheet.cell(row=row, column=col)
                    cell.border = thin_border
                    
                    # 表头加粗
                    if row == 1:
                        cell.font = Font(bold=True)
            
        except Exception as e:
            logger.error(f"应用基础样式失败: {str(e)}")
    
    def apply_ai_modification_styles(self, table_data: Dict, output_path: str, 
                                   modification_context: str = "", custom_styles: Dict = None) -> bool:
        """
        应用AI修改后的样式，保持用户自定义样式
        
        Args:
            table_data: 表格数据
            output_path: 输出路径
            modification_context: 修改上下文信息
            custom_styles: 用户自定义样式
            
        Returns:
            是否成功
        """
        try:
            # 如果有自定义样式，优先使用
            styles_to_apply = custom_styles or self.style_config
            
            # 根据修改上下文调整样式
            if modification_context:
                styles_to_apply = self._adjust_styles_for_modification(styles_to_apply, modification_context)
            
            # 生成Excel文件
            return self.generate_excel(table_data, output_path, "数据表格", styles_to_apply)
            
        except Exception as e:
            logger.error(f"应用AI修改样式失败: {str(e)}")
            return False
    
    def _adjust_styles_for_modification(self, base_styles: Dict, modification_context: str) -> Dict:
        """
        根据修改上下文调整样式
        
        Args:
            base_styles: 基础样式
            modification_context: 修改上下文
            
        Returns:
            调整后的样式
        """
        adjusted_styles = base_styles.copy()
        
        # 解析修改上下文，调整样式
        context_lower = modification_context.lower()
        
        # 如果涉及重要数据，使用强调样式
        if any(keyword in context_lower for keyword in ['重要', '关键', '主要', '核心']):
            adjusted_styles['header_style']['bg_color'] = '#FF6B6B'  # 红色表头
            
        # 如果涉及时间相关，使用时间主题样式
        elif any(keyword in context_lower for keyword in ['时间', '日期', '期限']):
            adjusted_styles['header_style']['bg_color'] = '#4ECDC4'  # 青色表头
            
        # 如果涉及数据统计，使用数据主题样式
        elif any(keyword in context_lower for keyword in ['统计', '数量', '总计', '平均']):
            adjusted_styles['header_style']['bg_color'] = '#45B7D1'  # 蓝色表头
        
        # 处理对齐相关的修改
        if any(keyword in context_lower for keyword in ['居中', '居中对齐', 'center']):
            # 解析哪一列需要居中
            if '类别' in modification_context:
                adjusted_styles['column_alignments'] = {'类别': 'center'}
            elif '第一列' in modification_context or '第1列' in modification_context:
                adjusted_styles['column_alignments'] = {0: 'center'}  # 按索引
        
        # 处理左对齐
        elif any(keyword in context_lower for keyword in ['左对齐', 'left']):
            if '类别' in modification_context:
                adjusted_styles['column_alignments'] = {'类别': 'left'}
            elif '第一列' in modification_context or '第1列' in modification_context:
                adjusted_styles['column_alignments'] = {0: 'left'}
                
        # 处理右对齐  
        elif any(keyword in context_lower for keyword in ['右对齐', 'right']):
            if '类别' in modification_context:
                adjusted_styles['column_alignments'] = {'类别': 'right'}
            elif '第一列' in modification_context or '第1列' in modification_context:
                adjusted_styles['column_alignments'] = {0: 'right'}
            
        return adjusted_styles
    
    def _auto_adjust_column_width(self, worksheet):
        """自动调整列宽"""
        for column in worksheet.columns:
            max_length = 0
            column_letter = get_column_letter(column[0].column)
            
            for cell in column:
                if cell.value:
                    # 计算内容长度（中文字符按2个字符计算）
                    content = str(cell.value)
                    length = len(content) + len([c for c in content if ord(c) > 127])
                    max_length = max(max_length, length)
            
            # 设置列宽，最小8，最大50
            adjusted_width = min(max(max_length + 2, 8), 50)
            worksheet.column_dimensions[column_letter].width = adjusted_width
    
    def _create_backup(self, file_path: str) -> str:
        """创建文件备份"""
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        base_name, ext = os.path.splitext(file_path)
        backup_path = f"{base_name}_backup_{timestamp}{ext}"
        
        import shutil
        shutil.copy2(file_path, backup_path)
        return backup_path
    
    def get_excel_preview(self, table_data: Dict, max_rows: int = 10) -> str:
        """
        生成Excel预览文本
        
        Args:
            table_data: 表格数据
            max_rows: 最大显示行数
            
        Returns:
            预览文本
        """
        if not self._validate_table_data(table_data):
            return "表格数据格式不正确"
        
        columns = table_data['columns']
        rows = table_data['rows']
        
        preview_lines = []
        
        # 表头
        header_line = " | ".join([f"{col:^10}" for col in columns])
        preview_lines.append(header_line)
        preview_lines.append("-" * len(header_line))
        
        # 数据行（最多显示max_rows行）
        display_rows = rows[:max_rows]
        for row in display_rows:
            row_line = " | ".join([f"{str(cell):^10}" for cell in row])
            preview_lines.append(row_line)
        
        # 如果还有更多行
        if len(rows) > max_rows:
            preview_lines.append(f"... 还有 {len(rows) - max_rows} 行数据")
        
        return "\n".join(preview_lines)
    
    def validate_output_path(self, output_path: str) -> bool:
        """验证输出路径"""
        try:
            # 检查文件扩展名
            _, ext = os.path.splitext(output_path.lower())
            if ext not in ['.xlsx', '.xls']:
                return False
            
            # 检查目录是否可写
            directory = os.path.dirname(output_path)
            if directory and not os.access(directory, os.W_OK):
                return False
            
            return True
            
        except Exception:
            return False