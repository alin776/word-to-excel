"""
用户界面模块
使用tkinter实现图形用户界面
"""

import os
import sys
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
import logging
from typing import Dict, Optional, Any
import json
import datetime

from .word_reader import WordReader
from .ai_processor import SparkAIProcessor
from .excel_generator import ExcelGenerator
from config import GUI_CONFIG, FILE_CONFIG

logger = logging.getLogger(__name__)

class MainApplication:
    """主应用程序界面"""
    
    def __init__(self, root: tk.Tk):
        self.root = root
        self.setup_window()
        
        # 初始化组件
        self.word_reader = WordReader()
        self.ai_processor = SparkAIProcessor()
        self.excel_generator = ExcelGenerator()
        
        # 数据存储
        self.current_document = None
        self.current_table_data = None
        self.current_output_path = None
        self.current_custom_styles = None  # 保存用户自定义样式
        
        # 创建界面
        self.create_widgets()
        self.setup_layout()
        
        # 绑定事件
        self.bind_events()
        
        logger.info("主界面初始化完成")
    
    def setup_window(self):
        """设置主窗口"""
        self.root.title(GUI_CONFIG['window_title'])
        self.root.geometry(GUI_CONFIG['window_size'])
        self.root.minsize(*map(int, GUI_CONFIG['min_window_size'].split('x')))
        
        # 设置图标（如果有的话）
        try:
            icon_path = os.path.join('resources', 'icons', 'app.ico')
            if os.path.exists(icon_path):
                self.root.iconbitmap(icon_path)
        except Exception:
            pass
        
        # 设置样式
        style = ttk.Style()
        style.theme_use('clam')
        
        # 自定义样式
        style.configure('Title.TLabel', font=('Arial', 14, 'bold'))
        style.configure('Header.TLabel', font=('Arial', 12, 'bold'))
        style.configure('Action.TButton', font=('Arial', 10, 'bold'))
    
    def create_widgets(self):
        """创建界面组件"""
        # 主框架
        self.main_frame = ttk.Frame(self.root, padding="10")
        
        # 工具栏
        self.toolbar_frame = ttk.Frame(self.main_frame)
        self.create_toolbar()
        
        # 内容区域
        self.content_frame = ttk.Frame(self.main_frame)
        self.create_content_area()
        
        # 交互区域
        self.interaction_frame = ttk.LabelFrame(self.main_frame, text="智能交互", padding="5")
        self.create_interaction_area()
        
        # 日志区域
        self.log_frame = ttk.LabelFrame(self.main_frame, text="操作日志", padding="5")
        self.create_log_area()
        
        # 状态栏
        self.status_frame = ttk.Frame(self.main_frame)
        self.create_status_bar()
    
    def create_toolbar(self):
        """创建工具栏"""
        # 文件操作按钮
        self.btn_open_word = ttk.Button(
            self.toolbar_frame, 
            text="选择Word文件", 
            style='Action.TButton',
            command=self.open_word_file
        )
        
        self.btn_convert = ttk.Button(
            self.toolbar_frame, 
            text="开始转换", 
            style='Action.TButton',
            command=self.start_conversion,
            state='disabled'
        )
        
        self.btn_save_excel = ttk.Button(
            self.toolbar_frame, 
            text="保存Excel", 
            style='Action.TButton',
            command=self.save_excel_file,
            state='disabled'
        )
        
        # 进度条
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(
            self.toolbar_frame,
            variable=self.progress_var,
            mode='determinate'
        )
    
    def create_content_area(self):
        """创建内容展示区域"""
        # 使用PanedWindow创建可调整大小的分栏
        self.paned_window = ttk.PanedWindow(self.content_frame, orient=tk.HORIZONTAL)
        
        # Word文档预览区
        self.word_frame = ttk.LabelFrame(self.paned_window, text="Word文档内容", padding="5")
        self.word_text = scrolledtext.ScrolledText(
            self.word_frame,
            wrap=tk.WORD,
            width=40,
            height=20,
            state='disabled'
        )
        self.word_text.pack(fill='both', expand=True)
        
        # Excel预览区
        self.excel_frame = ttk.LabelFrame(self.paned_window, text="Excel表格预览", padding="5")
        
        # 创建Treeview来显示表格
        self.create_table_view()
        
        # 添加到PanedWindow
        self.paned_window.add(self.word_frame, weight=1)
        self.paned_window.add(self.excel_frame, weight=1)
    
    def create_table_view(self):
        """创建表格视图"""
        # 表格框架
        self.table_frame = ttk.Frame(self.excel_frame)
        self.table_frame.pack(fill='both', expand=True)
        
        # Treeview
        self.table_tree = ttk.Treeview(self.table_frame)
        
        # 垂直滚动条
        self.table_scrollbar_v = ttk.Scrollbar(self.table_frame, orient="vertical", command=self.table_tree.yview)
        self.table_tree.configure(yscrollcommand=self.table_scrollbar_v.set)
        
        # 水平滚动条
        self.table_scrollbar_h = ttk.Scrollbar(self.table_frame, orient="horizontal", command=self.table_tree.xview)
        self.table_tree.configure(xscrollcommand=self.table_scrollbar_h.set)
        
        # 布局
        self.table_tree.grid(row=0, column=0, sticky='nsew')
        self.table_scrollbar_v.grid(row=0, column=1, sticky='ns')
        self.table_scrollbar_h.grid(row=1, column=0, sticky='ew')
        
        # 配置网格权重
        self.table_frame.grid_rowconfigure(0, weight=1)
        self.table_frame.grid_columnconfigure(0, weight=1)
    
    def create_interaction_area(self):
        """创建交互区域"""
        # 说明文本
        instruction_text = """输入修改指令，例如：
• "第一列改名为'姓名'"
• "按部门分行"
• "增加一列'备注'"
• "日期列格式化为yyyy-mm-dd"
• "按时间排序" """
        
        self.instruction_label = ttk.Label(
            self.interaction_frame,
            text=instruction_text,
            justify=tk.LEFT
        )
        
        # 输入框架
        self.input_frame = ttk.Frame(self.interaction_frame)
        
        self.modification_label = ttk.Label(self.input_frame, text="修改指令:")
        self.modification_entry = ttk.Entry(self.input_frame, width=60)
        self.btn_apply_modification = ttk.Button(
            self.input_frame,
            text="应用修改",
            command=self.apply_modification,
            state='disabled'
        )
        
        # 绑定回车键
        self.modification_entry.bind('<Return>', lambda e: self.apply_modification())
    
    def create_log_area(self):
        """创建日志区域"""
        self.log_text = scrolledtext.ScrolledText(
            self.log_frame,
            wrap=tk.WORD,
            width=80,
            height=6,
            state='disabled'
        )
        self.log_text.pack(fill='both', expand=True)
    
    def create_status_bar(self):
        """创建状态栏"""
        self.status_var = tk.StringVar(value="就绪")
        self.status_label = ttk.Label(
            self.status_frame,
            textvariable=self.status_var,
            relief=tk.SUNKEN
        )
    
    def setup_layout(self):
        """设置布局"""
        self.main_frame.pack(fill='both', expand=True)
        
        # 工具栏布局
        self.toolbar_frame.pack(fill='x', pady=(0, 10))
        self.btn_open_word.pack(side='left', padx=(0, 5))
        self.btn_convert.pack(side='left', padx=(0, 5))
        self.btn_save_excel.pack(side='left', padx=(0, 5))
        self.progress_bar.pack(side='right', fill='x', expand=True, padx=(20, 0))
        
        # 内容区域布局
        self.content_frame.pack(fill='both', expand=True, pady=(0, 10))
        self.paned_window.pack(fill='both', expand=True)
        
        # 交互区域布局
        self.interaction_frame.pack(fill='x', pady=(0, 10))
        self.instruction_label.pack(anchor='w', pady=(0, 5))
        self.input_frame.pack(fill='x')
        self.modification_label.pack(side='left')
        self.modification_entry.pack(side='left', fill='x', expand=True, padx=(5, 5))
        self.btn_apply_modification.pack(side='left')
        
        # 日志区域布局
        self.log_frame.pack(fill='x', pady=(0, 10))
        
        # 状态栏布局
        self.status_frame.pack(fill='x')
        self.status_label.pack(side='left', fill='x', expand=True)
    
    def bind_events(self):
        """绑定事件"""
        # 窗口关闭事件
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        
        # 简化的拖拽支持（基础版本）
        try:
            self.root.drop_target_register('*')
            self.root.dnd_bind('<<DropEnter>>', self.on_drag_enter)
            self.root.dnd_bind('<<Drop>>', self.on_file_drop)
        except AttributeError:
            # 如果不支持拖拽，跳过
            pass
    
    def log_message(self, message: str, level: str = "INFO"):
        """添加日志消息"""
        timestamp = datetime.datetime.now().strftime("%H:%M:%S")
        log_entry = f"[{timestamp}] {level}: {message}\n"
        
        self.log_text.config(state='normal')
        self.log_text.insert(tk.END, log_entry)
        self.log_text.see(tk.END)
        self.log_text.config(state='disabled')
        
        # 同时写入日志文件
        logger.log(getattr(logging, level), message)
    
    def update_status(self, status: str):
        """更新状态栏"""
        self.status_var.set(status)
        self.root.update_idletasks()
    
    def set_progress(self, value: float):
        """设置进度条"""
        self.progress_var.set(value)
        self.root.update_idletasks()
    
    def open_word_file(self):
        """打开Word文件"""
        file_types = [
            ("Word文档", "*.docx *.doc"),
            ("所有文件", "*.*")
        ]
        
        file_path = filedialog.askopenfilename(
            title="选择Word文档",
            filetypes=file_types
        )
        
        if file_path:
            self.load_word_document(file_path)
    
    def load_word_document(self, file_path: str):
        """加载Word文档"""
        try:
            self.update_status("正在读取Word文档...")
            self.set_progress(10)
            self.log_message(f"开始读取Word文档: {os.path.basename(file_path)}")
            
            # 在后台线程中读取文档
            def read_document():
                try:
                    document_info = self.word_reader.read_document(file_path)
                    
                    # 在主线程中更新UI
                    self.root.after(0, self.on_document_loaded, document_info)
                    
                except Exception as e:
                    self.root.after(0, self.on_document_load_error, str(e))
            
            thread = threading.Thread(target=read_document)
            thread.daemon = True
            thread.start()
            
        except Exception as e:
            self.log_message(f"读取文档失败: {str(e)}", "ERROR")
            messagebox.showerror("错误", f"读取文档失败:\n{str(e)}")
            self.update_status("就绪")
            self.set_progress(0)
    
    def on_document_loaded(self, document_info: Dict):
        """文档加载完成回调"""
        try:
            self.current_document = document_info
            
            # 显示文档内容
            self.display_word_content(document_info)
            
            # 启用转换按钮
            self.btn_convert.config(state='normal')
            
            self.set_progress(30)
            self.update_status("Word文档加载完成，可以开始转换")
            self.log_message("Word文档读取成功")
            
        except Exception as e:
            self.on_document_load_error(str(e))
    
    def on_document_load_error(self, error_message: str):
        """文档加载错误回调"""
        self.log_message(f"文档加载失败: {error_message}", "ERROR")
        messagebox.showerror("加载失败", f"文档加载失败:\n{error_message}")
        self.update_status("就绪")
        self.set_progress(0)
    
    def display_word_content(self, document_info: Dict):
        """显示Word文档内容"""
        self.word_text.config(state='normal')
        self.word_text.delete(1.0, tk.END)
        
        # 显示文档摘要
        summary = self.word_reader.get_document_summary(document_info)
        self.word_text.insert(tk.END, f"=== 文档信息 ===\n{summary}\n\n")
        
        # 显示内容预览
        full_text = document_info['full_text']
        preview_text = full_text[:2000] + "\n..." if len(full_text) > 2000 else full_text
        self.word_text.insert(tk.END, f"=== 内容预览 ===\n{preview_text}")
        
        self.word_text.config(state='disabled')
    
    def start_conversion(self):
        """开始转换"""
        if not self.current_document:
            messagebox.showwarning("警告", "请先加载Word文档")
            return
        
        try:
            self.update_status("正在使用AI分析文档...")
            self.set_progress(40)
            self.log_message("开始AI文档分析")
            
            # 禁用按钮
            self.btn_convert.config(state='disabled')
            
            # 在后台线程中处理
            def process_document():
                try:
                    full_text = self.current_document['full_text']
                    result = self.ai_processor.process_document_to_table(full_text)
                    
                    # 在主线程中更新UI
                    self.root.after(0, self.on_conversion_completed, result)
                    
                except Exception as e:
                    self.root.after(0, self.on_conversion_error, str(e))
            
            thread = threading.Thread(target=process_document)
            thread.daemon = True
            thread.start()
            
        except Exception as e:
            self.log_message(f"转换启动失败: {str(e)}", "ERROR")
            messagebox.showerror("错误", f"转换启动失败:\n{str(e)}")
            self.btn_convert.config(state='normal')
            self.update_status("就绪")
            self.set_progress(0)
    
    def on_conversion_completed(self, result: Dict):
        """转换完成回调"""
        try:
            if result['success']:
                self.current_table_data = result['table_data']
                
                # 显示表格数据
                self.display_table_data(self.current_table_data)
                
                # 启用相关按钮
                self.btn_save_excel.config(state='normal')
                self.btn_apply_modification.config(state='normal')
                
                self.set_progress(80)
                self.update_status("AI分析完成，表格数据已生成")
                self.log_message("AI文档分析成功")
                
                # 显示分析结果
                if 'analysis' in result:
                    self.log_message(f"AI分析: {result['analysis']}")
                
            else:
                error_message = result.get('error', '未知错误')
                self.log_message(f"AI分析失败: {error_message}", "ERROR")
                messagebox.showerror("转换失败", f"AI分析失败:\n{error_message}")
                
                # 如果有原始响应，显示在日志中
                if 'raw_response' in result:
                    self.log_message(f"AI原始响应: {result['raw_response']}")
                
                self.btn_convert.config(state='normal')
                self.update_status("AI分析失败")
            
            self.set_progress(0)
            
        except Exception as e:
            self.on_conversion_error(str(e))
    
    def on_conversion_error(self, error_message: str):
        """转换错误回调"""
        self.log_message(f"转换过程出错: {error_message}", "ERROR")
        messagebox.showerror("转换错误", f"转换过程出错:\n{error_message}")
        self.btn_convert.config(state='normal')
        self.update_status("转换失败")
        self.set_progress(0)
    
    def display_table_data(self, table_data: Dict):
        """显示表格数据"""
        try:
            # 清除现有数据
            self.table_tree.delete(*self.table_tree.get_children())
            
            columns = table_data['columns']
            rows = table_data['rows']
            
            # 设置列
            self.table_tree['columns'] = [f'col{i}' for i in range(len(columns))]
            self.table_tree['show'] = 'headings'
            
            # 设置列标题和宽度
            for i, col_name in enumerate(columns):
                col_id = f'col{i}'
                self.table_tree.heading(col_id, text=col_name)
                self.table_tree.column(col_id, width=150, minwidth=50)
            
            # 插入数据行
            for row_data in rows:
                self.table_tree.insert('', 'end', values=row_data)
            
            self.log_message(f"表格显示完成: {len(columns)}列 x {len(rows)}行")
            
        except Exception as e:
            self.log_message(f"表格显示失败: {str(e)}", "ERROR")
    
    def apply_modification(self):
        """应用修改"""
        modification_text = self.modification_entry.get().strip()
        if not modification_text:
            messagebox.showwarning("警告", "请输入修改指令")
            return
        
        if not self.current_table_data:
            messagebox.showwarning("警告", "没有可修改的表格数据")
            return
        
        try:
            self.update_status("正在处理修改指令...")
            self.set_progress(20)
            self.log_message(f"应用修改指令: {modification_text}")
            
            # 禁用按钮
            self.btn_apply_modification.config(state='disabled')
            
            # 在后台线程中处理
            def process_modification():
                try:
                    result = self.ai_processor.process_modification_request(
                        self.current_table_data, 
                        modification_text
                    )
                    
                    # 如果修改成功，保持样式信息
                    if result['success']:
                        result['modification_context'] = modification_text
                    
                    # 在主线程中更新UI
                    self.root.after(0, self.on_modification_completed, result)
                    
                except Exception as e:
                    self.root.after(0, self.on_modification_error, str(e))
            
            thread = threading.Thread(target=process_modification)
            thread.daemon = True
            thread.start()
            
        except Exception as e:
            self.log_message(f"修改处理失败: {str(e)}", "ERROR")
            messagebox.showerror("错误", f"修改处理失败:\n{str(e)}")
            self.btn_apply_modification.config(state='normal')
            self.update_status("就绪")
            self.set_progress(0)
    
    def on_modification_completed(self, result: Dict):
        """修改完成回调"""
        try:
            if result['success']:
                self.current_table_data = result['table_data']
                
                # 保存修改上下文到自定义样式
                if 'modification_context' in result:
                    modification_context = result['modification_context']
                    
                    # 创建或更新自定义样式
                    if not self.current_custom_styles:
                        self.current_custom_styles = self.excel_generator.style_config.copy()
                    
                    # 根据修改上下文调整样式
                    self.current_custom_styles = self.excel_generator._adjust_styles_for_modification(
                        self.current_custom_styles, 
                        modification_context
                    )
                    
                    self.log_message(f"已保存样式修改: {modification_context}")
                    
                    # 显示调试信息
                    if 'column_alignments' in self.current_custom_styles:
                        alignment_info = self.current_custom_styles['column_alignments']
                        self.log_message(f"列对齐设置: {alignment_info}")
                        self.log_message("注意：GUI预览不显示Excel样式，请保存Excel文件查看对齐效果")
                
                # 更新表格显示
                self.display_table_data(self.current_table_data)
                
                # 清空输入框
                self.modification_entry.delete(0, tk.END)
                
                self.update_status("修改应用成功")
                self.log_message("表格修改成功")
                
                # 显示修改说明
                if 'changes_made' in result:
                    self.log_message(f"修改内容: {result['changes_made']}")
                
            else:
                error_message = result.get('error', '未知错误')
                self.log_message(f"修改失败: {error_message}", "ERROR")
                messagebox.showerror("修改失败", f"修改失败:\n{error_message}")
                
                self.update_status("修改失败")
            
            self.btn_apply_modification.config(state='normal')
            self.set_progress(0)
            
        except Exception as e:
            self.on_modification_error(str(e))
    
    def on_modification_error(self, error_message: str):
        """修改错误回调"""
        self.log_message(f"修改过程出错: {error_message}", "ERROR")
        messagebox.showerror("修改错误", f"修改过程出错:\n{error_message}")
        self.btn_apply_modification.config(state='normal')
        self.update_status("修改失败")
        self.set_progress(0)
    
    def save_excel_file(self):
        """保存Excel文件"""
        if not self.current_table_data:
            messagebox.showwarning("警告", "没有可保存的表格数据")
            return
        
        file_types = [
            ("Excel文档", "*.xlsx"),
            ("Excel文档(旧版)", "*.xls"),
            ("所有文件", "*.*")
        ]
        
        # 生成默认文件名
        default_name = "转换结果.xlsx"
        if self.current_document:
            base_name = os.path.splitext(self.current_document['file_name'])[0]
            default_name = f"{base_name}_转换结果.xlsx"
        
        file_path = filedialog.asksaveasfilename(
            title="保存Excel文件",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=file_types
        )
        
        if file_path:
            self.save_excel_to_path(file_path)
    
    def save_excel_to_path(self, file_path: str):
        """保存Excel到指定路径"""
        try:
            self.update_status("正在保存Excel文件...")
            self.set_progress(60)
            self.log_message(f"开始保存Excel文件: {os.path.basename(file_path)}")
            
            # 在后台线程中保存
            def save_file():
                try:
                    success = self.excel_generator.generate_excel(
                        self.current_table_data,
                        file_path,
                        "数据表格",
                        self.current_custom_styles  # 使用用户自定义样式
                    )
                    
                    # 在主线程中更新UI
                    self.root.after(0, self.on_save_completed, success, file_path)
                    
                except Exception as e:
                    self.root.after(0, self.on_save_error, str(e))
            
            thread = threading.Thread(target=save_file)
            thread.daemon = True
            thread.start()
            
        except Exception as e:
            self.log_message(f"保存启动失败: {str(e)}", "ERROR")
            messagebox.showerror("错误", f"保存启动失败:\n{str(e)}")
            self.update_status("就绪")
            self.set_progress(0)
    
    def on_save_completed(self, success: bool, file_path: str):
        """保存完成回调"""
        if success:
            self.current_output_path = file_path
            self.set_progress(100)
            self.update_status("Excel文件保存成功")
            self.log_message(f"Excel文件保存成功: {os.path.basename(file_path)}")
            
            # 询问是否打开文件
            if messagebox.askyesno("保存成功", f"Excel文件已保存到:\n{file_path}\n\n是否现在打开文件?"):
                try:
                    os.startfile(file_path)
                except Exception as e:
                    self.log_message(f"打开文件失败: {str(e)}", "ERROR")
        else:
            self.log_message("Excel文件保存失败", "ERROR")
            messagebox.showerror("保存失败", "Excel文件保存失败")
            self.update_status("保存失败")
        
        self.set_progress(0)
    
    def on_save_error(self, error_message: str):
        """保存错误回调"""
        self.log_message(f"保存过程出错: {error_message}", "ERROR")
        messagebox.showerror("保存错误", f"保存过程出错:\n{error_message}")
        self.update_status("保存失败")
        self.set_progress(0)
    
    def on_drag_enter(self, event):
        """拖拽进入事件"""
        pass
    
    def on_file_drop(self, event):
        """文件拖放事件"""
        files = self.root.tk.splitlist(event.data)
        if files:
            file_path = files[0]
            if self.word_reader.is_supported_format(file_path):
                self.load_word_document(file_path)
            else:
                messagebox.showwarning("不支持的格式", "请拖拽Word文档(.docx 或 .doc)")
    
    def on_closing(self):
        """窗口关闭事件"""
        if messagebox.askokcancel("退出", "确定要退出程序吗?"):
            self.log_message("程序退出")
            self.root.destroy()