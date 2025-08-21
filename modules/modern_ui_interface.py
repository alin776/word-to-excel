"""
现代化用户界面模块
使用tkinter实现美观、人性化的图形用户界面
"""

import os
import sys
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
import logging
import time
from typing import Dict, Optional, Any
import json
import datetime

from .word_reader import WordReader
from .ai_processor import SparkAIProcessor
from .excel_generator import ExcelGenerator
from config import GUI_CONFIG, FILE_CONFIG

logger = logging.getLogger(__name__)

class ProgressTracker:
    """进度跟踪器"""
    
    def __init__(self):
        self.current_step = 0
        self.total_steps = 5
        self.step_descriptions = [
            "准备处理文档...",
            "读取Word文档内容...", 
            "AI智能分析中...",
            "生成表格结构...",
            "应用样式设置..."
        ]
        self.estimated_times = [1, 3, 15, 2, 1]  # 预估时间(秒)
        self.start_time = None
        
        # 修改操作的步骤
        self.modification_steps = [
            "解析修改指令...",
            "分析原始文档...",
            "AI智能修改中...", 
            "应用新样式...",
            "更新表格数据..."
        ]
        self.modification_times = [1, 2, 10, 2, 1]  # 修改预估时间
    
    def start(self):
        """开始进度跟踪"""
        self.start_time = time.time()
        self.current_step = 0
        
    def start_modification(self):
        """开始修改进度跟踪"""
        self.start_time = time.time()
        self.current_step = 0
        self.step_descriptions = self.modification_steps
        self.estimated_times = self.modification_times
        self.total_steps = len(self.modification_steps)
        
    def next_step(self):
        """下一步"""
        self.current_step = min(self.current_step + 1, self.total_steps - 1)
        
    def get_progress_info(self):
        """获取进度信息"""
        if self.start_time is None:
            return 0, "准备中...", 0
            
        elapsed = time.time() - self.start_time
        
        # 计算总预估时间和已用时间
        total_estimated = sum(self.estimated_times)
        used_time = sum(self.estimated_times[:self.current_step])
        current_step_time = self.estimated_times[self.current_step] if self.current_step < len(self.estimated_times) else 0
        
        progress = (used_time + min(elapsed - used_time, current_step_time)) / total_estimated * 100
        progress = min(progress, 95)  # 最多显示95%
        
        remaining = max(0, total_estimated - elapsed)
        
        description = self.step_descriptions[self.current_step] if self.current_step < len(self.step_descriptions) else "处理中..."
        
        return progress, description, remaining

class LogWindow:
    """日志弹窗"""
    
    def __init__(self, parent, config, log_messages):
        self.parent = parent
        self.config = config
        self.log_messages = log_messages
        self.window = None
        
    def show(self):
        """显示日志窗口"""
        if self.window:
            self.window.lift()
            return
            
        self.window = tk.Toplevel(self.parent)
        self.window.title("操作日志")
        self.window.geometry("800x500")
        self.window.configure(bg=self.config['background_color'])
        
        # 居中显示
        self.center_window()
        
        # 创建日志内容
        self.create_log_content()
        
        # 绑定关闭事件
        self.window.protocol("WM_DELETE_WINDOW", self.on_close)
    
    def center_window(self):
        """窗口居中"""
        self.window.update_idletasks()
        width = 800
        height = 500
        x = self.parent.winfo_rootx() + (self.parent.winfo_width() - width) // 2
        y = self.parent.winfo_rooty() + (self.parent.winfo_height() - height) // 2
        self.window.geometry(f'{width}x{height}+{x}+{y}')
    
    def create_log_content(self):
        """创建日志内容"""
        # 标题
        title_frame = tk.Frame(self.window, bg=self.config['background_color'])
        title_frame.pack(fill='x', padx=20, pady=(20, 10))
        
        tk.Label(title_frame,
            text="📝 详细操作日志",
            font=(self.config['font_family'], 16, 'bold'),
            fg=self.config['text_primary'],
            bg=self.config['background_color']
        ).pack(side='left')
        
        # 清空按钮
        clear_btn = tk.Button(title_frame,
            text="清空日志",
            font=(self.config['font_family'], 10),
            bg=self.config['danger_color'],
            fg='white',
            border=0,
            padx=15,
            pady=5,
            cursor='hand2',
            command=self.clear_logs
        )
        clear_btn.pack(side='right')
        
        # 日志内容
        content_frame = tk.Frame(self.window, bg=self.config['card_color'], relief='solid', bd=1)
        content_frame.pack(fill='both', expand=True, padx=20, pady=(0, 20))
        
        self.log_text = scrolledtext.ScrolledText(content_frame,
            font=(self.config['font_family'], 11),
            wrap='word',
            bg=self.config['background_color'],
            fg=self.config['text_primary'],
            relief='flat',
            padx=15,
            pady=15
        )
        self.log_text.pack(fill='both', expand=True, padx=15, pady=15)
        
        # 显示现有日志
        self.refresh_logs()
    
    def refresh_logs(self):
        """刷新日志显示"""
        self.log_text.delete(1.0, tk.END)
        for message in self.log_messages:
            self.log_text.insert(tk.END, message)
        self.log_text.see(tk.END)
    
    def clear_logs(self):
        """清空日志"""
        self.log_messages.clear()
        self.log_text.delete(1.0, tk.END)
    
    def on_close(self):
        """关闭窗口"""
        self.window.destroy()
        self.window = None

class ModernUI:
    """现代化UI主类"""
    
    def __init__(self, root: tk.Tk):
        self.root = root
        self.config = GUI_CONFIG
        
        # 初始化组件
        self.word_reader = WordReader()
        self.ai_processor = SparkAIProcessor()
        self.excel_generator = ExcelGenerator()
        self.progress_tracker = ProgressTracker()
        
        # 数据存储
        self.current_document = None
        self.current_table_data = None
        self.current_output_path = None
        self.current_custom_styles = None
        
        # UI组件引用
        self.progress_vars = {}
        self.status_labels = {}
        self.animated_widgets = []
        
        # 日志系统
        self.log_messages = []
        self.log_window = None
        
        # AI分析结果
        self.current_analysis = ""
        
        # 初始化界面
        self.setup_window()
        self.setup_styles()
        self.create_modern_interface()
        self.start_progress_updater()
        
        logger.info("现代化界面初始化完成")
    
    def setup_window(self):
        """设置主窗口"""
        self.root.title(self.config['window_title'])
        self.root.geometry(self.config['window_size'])
        self.root.minsize(*map(int, self.config['min_window_size'].split('x')))
        self.root.configure(bg=self.config['background_color'])
        
        # 居中显示窗口
        self.center_window()
    
    def center_window(self):
        """窗口居中显示"""
        self.root.update_idletasks()
        width = self.root.winfo_width()
        height = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f'{width}x{height}+{x}+{y}')
    
    def setup_styles(self):
        """设置现代化样式"""
        style = ttk.Style()
        style.theme_use('clam')
        
        # 主要按钮样式
        style.configure('Primary.TButton',
            background=self.config['primary_color'],
            foreground='white',
            font=(self.config['font_family'], self.config['font_size_medium'], 'bold'),
            padding=(15, 10),
            relief='flat'
        )
        
        style.map('Primary.TButton',
            background=[('active', self.config['accent_color']),
                       ('pressed', self.config['primary_color'])]
        )
        
        # 成功按钮样式
        style.configure('Success.TButton',
            background=self.config['success_color'],
            foreground='white',
            font=(self.config['font_family'], self.config['font_size_medium'], 'bold'),
            padding=(15, 10),
            relief='flat'
        )
        
        # 警告按钮样式
        style.configure('Warning.TButton',
            background=self.config['warning_color'],
            foreground='white',
            font=(self.config['font_family'], self.config['font_size_medium'], 'bold'),
            padding=(10, 8),
            relief='flat'
        )
        
        # 卡片框架样式
        style.configure('Card.TFrame',
            background=self.config['card_color'],
            relief='solid',
            borderwidth=1
        )
        
        # 标题标签样式
        style.configure('Title.TLabel',
            font=(self.config['font_family'], self.config['font_size_large'], 'bold'),
            foreground=self.config['text_primary'],
            background=self.config['card_color']
        )
        
        # 副标题样式
        style.configure('Subtitle.TLabel',
            font=(self.config['font_family'], self.config['font_size_medium']),
            foreground=self.config['text_secondary'],
            background=self.config['card_color']
        )
        
        # 进度条样式
        style.configure('Modern.Horizontal.TProgressbar',
            background=self.config['primary_color'],
            troughcolor=self.config['border_color'],
            borderwidth=0,
            lightcolor=self.config['primary_color'],
            darkcolor=self.config['primary_color']
        )
    
    def create_modern_interface(self):
        """创建现代化界面"""
        # 主容器
        main_container = tk.Frame(self.root, bg=self.config['background_color'])
        main_container.pack(fill='both', expand=True, padx=20, pady=20)
        
        # 标题区域
        self.create_header(main_container)
        
        # 主要内容区域
        self.create_content_area(main_container)
        
        # 底部状态区域
        self.create_footer(main_container)
    
    def create_header(self, parent):
        """创建标题区域"""
        header_frame = tk.Frame(parent, bg=self.config['background_color'], height=80)
        header_frame.pack(fill='x', pady=(0, 20))
        header_frame.pack_propagate(False)
        
        # 主标题
        title_label = tk.Label(header_frame,
            text="🚀 Word转Excel AI助手",
            font=(self.config['font_family'], 24, 'bold'),
            fg=self.config['primary_color'],
            bg=self.config['background_color']
        )
        title_label.pack(side='left', pady=10)
        
        # 版本信息
        version_label = tk.Label(header_frame,
            text="v2.0",
            font=(self.config['font_family'], 12),
            fg=self.config['text_secondary'],
            bg=self.config['background_color']
        )
        version_label.pack(side='left', padx=(10, 0), pady=15)
        
        # 联系作者信息
        contact_label = tk.Label(header_frame,
            text="💬 联系作者阿凌 QQ:1751782173",
            font=(self.config['font_family'], 10),
            fg=self.config['text_secondary'],
            bg=self.config['background_color'],
            cursor='hand2'
        )
        contact_label.pack(side='right', padx=(0, 20), pady=15)
        
        def copy_qq_number(event):
            """复制QQ号到剪贴板"""
            try:
                self.root.clipboard_clear()
                self.root.clipboard_append("1751782173")
                self.log_message("QQ号已复制到剪贴板: 1751782173", "INFO")
                messagebox.showinfo("提示", "QQ号 1751782173 已复制到剪贴板！")
            except Exception as e:
                messagebox.showerror("错误", f"复制失败: {str(e)}")
        
        contact_label.bind("<Button-1>", copy_qq_number)
        
        # 状态指示器
        self.status_indicator = tk.Label(header_frame,
            text="● 就绪",
            font=(self.config['font_family'], 12, 'bold'),
            fg=self.config['success_color'],
            bg=self.config['background_color']
        )
        self.status_indicator.pack(side='right', pady=15)
    
    def create_content_area(self, parent):
        """创建主要内容区域"""
        content_frame = tk.Frame(parent, bg=self.config['background_color'])
        content_frame.pack(fill='both', expand=True)
        
        # 左侧控制面板
        self.create_control_panel(content_frame)
        
        # 右侧预览区域
        self.create_preview_area(content_frame)
    
    def create_control_panel(self, parent):
        """创建左侧控制面板"""
        # 控制面板容器
        control_frame = tk.Frame(parent, bg=self.config['background_color'], width=400)
        control_frame.pack(side='left', fill='y', padx=(0, 20))
        control_frame.pack_propagate(False)
        
        # 文件操作卡片
        self.create_file_card(control_frame)
        
        # 进度显示卡片
        self.create_progress_card(control_frame)
        
        # AI交互卡片
        self.create_ai_card(control_frame)
    
    def create_file_card(self, parent):
        """创建文件操作卡片"""
        card = tk.Frame(parent, bg=self.config['card_color'], relief='solid', bd=1)
        card.pack(fill='x', pady=(0, 15))
        
        # 卡片标题
        title_frame = tk.Frame(card, bg=self.config['card_color'])
        title_frame.pack(fill='x', padx=20, pady=(20, 10))
        
        tk.Label(title_frame,
            text="📁 文件操作",
            font=(self.config['font_family'], 14, 'bold'),
            fg=self.config['text_primary'],
            bg=self.config['card_color']
        ).pack(side='left')
        
        # 文件选择区域
        file_frame = tk.Frame(card, bg=self.config['card_color'])
        file_frame.pack(fill='x', padx=20, pady=(0, 15))
        
        # 选择Word文件按钮
        self.btn_select_word = tk.Button(file_frame,
            text="🔍 选择Word文档",
            font=(self.config['font_family'], 12, 'bold'),
            bg=self.config['primary_color'],
            fg='white',
            border=0,
            pady=12,
            cursor='hand2',
            command=self.select_word_file
        )
        self.btn_select_word.pack(fill='x', pady=(0, 10))
        
        # 文件信息显示
        self.file_info_label = tk.Label(file_frame,
            text="未选择文件",
            font=(self.config['font_family'], 10),
            fg=self.config['text_secondary'],
            bg=self.config['card_color'],
            anchor='w'
        )
        self.file_info_label.pack(fill='x')
        
        # 操作按钮区域
        button_frame = tk.Frame(card, bg=self.config['card_color'])
        button_frame.pack(fill='x', padx=20, pady=(0, 20))
        
        # 开始转换按钮
        self.btn_convert = tk.Button(button_frame,
            text="🤖 AI智能转换",
            font=(self.config['font_family'], 12, 'bold'),
            bg=self.config['accent_color'],
            fg='white',
            border=0,
            pady=12,
            cursor='hand2',
            state='disabled',
            command=self.start_conversion
        )
        self.btn_convert.pack(fill='x', pady=(0, 8))
        
        # 保存Excel按钮
        self.btn_save = tk.Button(button_frame,
            text="💾 保存Excel文件",
            font=(self.config['font_family'], 12, 'bold'),
            bg=self.config['success_color'],
            fg='white',
            border=0,
            pady=12,
            cursor='hand2',
            state='disabled',
            command=self.save_excel
        )
        self.btn_save.pack(fill='x')
    
    def create_progress_card(self, parent):
        """创建进度显示卡片"""
        self.progress_card = tk.Frame(parent, bg=self.config['card_color'], relief='solid', bd=1)
        self.progress_card.pack(fill='x', pady=(0, 15))
        
        # 卡片标题
        title_frame = tk.Frame(self.progress_card, bg=self.config['card_color'])
        title_frame.pack(fill='x', padx=20, pady=(20, 10))
        
        tk.Label(title_frame,
            text="⚡ 处理进度",
            font=(self.config['font_family'], 14, 'bold'),
            fg=self.config['text_primary'],
            bg=self.config['card_color']
        ).pack(side='left')
        
        # 进度条
        progress_frame = tk.Frame(self.progress_card, bg=self.config['card_color'])
        progress_frame.pack(fill='x', padx=20, pady=(0, 15))
        
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(progress_frame,
            variable=self.progress_var,
            mode='determinate',
            style='Modern.Horizontal.TProgressbar',
            length=300
        )
        self.progress_bar.pack(fill='x')
        
        # 进度信息
        info_frame = tk.Frame(self.progress_card, bg=self.config['card_color'])
        info_frame.pack(fill='x', padx=20, pady=(0, 20))
        
        # 当前步骤
        self.progress_step_label = tk.Label(info_frame,
            text="等待开始...",
            font=(self.config['font_family'], 11, 'bold'),
            fg=self.config['text_primary'],
            bg=self.config['card_color'],
            anchor='w'
        )
        self.progress_step_label.pack(fill='x')
        
        # 时间信息
        self.progress_time_label = tk.Label(info_frame,
            text="",
            font=(self.config['font_family'], 10),
            fg=self.config['text_secondary'],
            bg=self.config['card_color'],
            anchor='w'
        )
        self.progress_time_label.pack(fill='x', pady=(5, 0))
        
        # 初始状态隐藏进度卡片
        self.progress_card.pack_forget()
    
    def create_ai_card(self, parent):
        """创建AI交互卡片"""
        card = tk.Frame(parent, bg=self.config['card_color'], relief='solid', bd=1)
        card.pack(fill='x', pady=(0, 15))
        
        # 卡片标题
        title_frame = tk.Frame(card, bg=self.config['card_color'])
        title_frame.pack(fill='x', padx=20, pady=(20, 10))
        
        tk.Label(title_frame,
            text="🎯 智能修改",
            font=(self.config['font_family'], 14, 'bold'),
            fg=self.config['text_primary'],
            bg=self.config['card_color']
        ).pack(side='left')
        
        # 说明文字
        desc_frame = tk.Frame(card, bg=self.config['card_color'])
        desc_frame.pack(fill='x', padx=20, pady=(0, 15))
        
        desc_text = "使用自然语言告诉AI如何调整表格：\n• \"类别列设置居中对齐\"\n• \"按价格从高到低排序\"\n• \"增加一列备注\""
        
        tk.Label(desc_frame,
            text=desc_text,
            font=(self.config['font_family'], 10),
            fg=self.config['text_secondary'],
            bg=self.config['card_color'],
            anchor='w',
            justify='left'
        ).pack(fill='x')
        
        # 输入区域
        input_frame = tk.Frame(card, bg=self.config['card_color'])
        input_frame.pack(fill='x', padx=20, pady=(0, 15))
        
        self.ai_input = tk.Text(input_frame,
            height=3,
            font=(self.config['font_family'], 11),
            wrap='word',
            relief='solid',
            bd=1,
            padx=10,
            pady=8
        )
        self.ai_input.pack(fill='x')
        
        # 应用按钮
        button_frame = tk.Frame(card, bg=self.config['card_color'])
        button_frame.pack(fill='x', padx=20, pady=(0, 20))
        
        self.btn_apply = tk.Button(button_frame,
            text="✨ 应用修改",
            font=(self.config['font_family'], 12, 'bold'),
            bg=self.config['warning_color'],
            fg='white',
            border=0,
            pady=10,
            cursor='hand2',
            state='disabled',
            command=self.apply_modification
        )
        self.btn_apply.pack(fill='x')
    
    def create_preview_area(self, parent):
        """创建右侧预览区域"""
        preview_frame = tk.Frame(parent, bg=self.config['background_color'])
        preview_frame.pack(side='left', fill='both', expand=True)
        
        # 预览卡片
        preview_card = tk.Frame(preview_frame, bg=self.config['card_color'], relief='solid', bd=1)
        preview_card.pack(fill='both', expand=True)
        
        # 预览标题
        title_frame = tk.Frame(preview_card, bg=self.config['card_color'])
        title_frame.pack(fill='x', padx=20, pady=(20, 15))
        
        tk.Label(title_frame,
            text="📊 表格预览",
            font=(self.config['font_family'], 14, 'bold'),
            fg=self.config['text_primary'],
            bg=self.config['card_color']
        ).pack(side='left')
        
        # 预览提示
        self.preview_hint = tk.Label(title_frame,
            text="样式效果需保存Excel查看",
            font=(self.config['font_family'], 10),
            fg=self.config['warning_color'],
            bg=self.config['card_color']
        )
        self.preview_hint.pack(side='right')
        
        # 表格预览区域
        table_frame = tk.Frame(preview_card, bg=self.config['card_color'])
        table_frame.pack(fill='both', expand=True, padx=20, pady=(0, 20))
        
        # 创建Treeview
        self.table_tree = ttk.Treeview(table_frame, show='headings')
        
        # 滚动条
        v_scrollbar = ttk.Scrollbar(table_frame, orient="vertical", command=self.table_tree.yview)
        h_scrollbar = ttk.Scrollbar(table_frame, orient="horizontal", command=self.table_tree.xview)
        
        self.table_tree.configure(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)
        
        # 布局
        self.table_tree.grid(row=0, column=0, sticky='nsew')
        v_scrollbar.grid(row=0, column=1, sticky='ns')
        h_scrollbar.grid(row=1, column=0, sticky='ew')
        
        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)
        
        # 空状态提示
        self.empty_state_label = tk.Label(table_frame,
            text="🎯 选择Word文档开始转换",
            font=(self.config['font_family'], 16),
            fg=self.config['text_secondary'],
            bg=self.config['card_color']
        )
        self.empty_state_label.place(relx=0.5, rely=0.5, anchor='center')
    
    def create_footer(self, parent):
        """创建底部状态区域"""
        footer_frame = tk.Frame(parent, bg=self.config['background_color'], height=120)
        footer_frame.pack(fill='x', pady=(20, 0))
        footer_frame.pack_propagate(False)
        
        # AI分析结果区域
        analysis_frame = tk.Frame(footer_frame, bg=self.config['card_color'], relief='solid', bd=1)
        analysis_frame.pack(fill='both', expand=True, pady=(0, 10))
        
        # 分析标题
        analysis_title_frame = tk.Frame(analysis_frame, bg=self.config['card_color'])
        analysis_title_frame.pack(fill='x', padx=15, pady=(10, 5))
        
        tk.Label(analysis_title_frame,
            text="🧠 AI分析结果",
            font=(self.config['font_family'], 12, 'bold'),
            fg=self.config['text_primary'],
            bg=self.config['card_color']
        ).pack(side='left')
        
        # AI分析内容
        self.analysis_text = scrolledtext.ScrolledText(analysis_frame,
            height=4,
            font=(self.config['font_family'], 10),
            wrap='word',
            bg=self.config['background_color'],
            fg=self.config['text_primary'],
            relief='flat',
            padx=10,
            pady=5,
            state='disabled'
        )
        self.analysis_text.pack(fill='both', expand=True, padx=15, pady=(0, 10))
        
        # 显示初始提示
        self.analysis_text.config(state='normal')
        self.analysis_text.insert(tk.END, "等待AI分析文档...")
        self.analysis_text.config(state='disabled')
        
        # 底部按钮区域
        button_frame = tk.Frame(footer_frame, bg=self.config['background_color'])
        button_frame.pack(fill='x')
        
        # 查看日志按钮
        self.btn_show_logs = tk.Button(button_frame,
            text="📝 查看详细日志",
            font=(self.config['font_family'], 11, 'bold'),
            bg=self.config['text_secondary'],
            fg='white',
            border=0,
            padx=20,
            pady=8,
            cursor='hand2',
            command=self.show_log_window
        )
        self.btn_show_logs.pack(side='left')
        
        # 日志计数显示
        self.log_count_label = tk.Label(button_frame,
            text="(0条记录)",
            font=(self.config['font_family'], 10),
            fg=self.config['text_secondary'],
            bg=self.config['background_color']
        )
        self.log_count_label.pack(side='left', padx=(10, 0))
    
    def start_progress_updater(self):
        """启动进度更新器"""
        def update_progress():
            if hasattr(self, 'progress_tracker') and self.progress_tracker.start_time:
                progress, description, remaining = self.progress_tracker.get_progress_info()
                
                self.progress_var.set(progress)
                self.progress_step_label.config(text=description)
                
                if remaining > 0:
                    time_text = f"预计剩余: {int(remaining)}秒"
                else:
                    time_text = "即将完成..."
                
                self.progress_time_label.config(text=time_text)
            
            # 继续更新
            self.root.after(self.config['progress_update_interval'], update_progress)
        
        update_progress()
    
    # 以下是事件处理方法
    def select_word_file(self):
        """选择Word文件"""
        file_types = [("Word文档", "*.docx *.doc"), ("所有文件", "*.*")]
        file_path = filedialog.askopenfilename(title="选择Word文档", filetypes=file_types)
        
        if file_path:
            self.load_word_document(file_path)
    
    def load_word_document(self, file_path: str):
        """加载Word文档"""
        try:
            # 更新UI状态
            self.update_status("正在读取Word文档...", "warning")
            self.file_info_label.config(text=f"正在加载: {os.path.basename(file_path)}")
            
            def read_document():
                try:
                    document_info = self.word_reader.read_document(file_path)
                    self.root.after(0, self.on_document_loaded, document_info)
                except Exception as e:
                    self.root.after(0, self.on_document_load_error, str(e))
            
            thread = threading.Thread(target=read_document)
            thread.daemon = True
            thread.start()
            
        except Exception as e:
            self.log_message(f"文档加载失败: {str(e)}", "ERROR")
            messagebox.showerror("错误", f"文档加载失败:\\n{str(e)}")
    
    def on_document_loaded(self, document_info: Dict):
        """文档加载完成回调"""
        try:
            self.current_document = document_info
            
            # 更新UI
            filename = os.path.basename(document_info['file_path'])
            self.file_info_label.config(text=f"✓ 已加载: {filename}")
            self.btn_convert.config(state='normal')
            self.empty_state_label.config(text="📄 Word文档已加载，点击AI转换")
            
            self.update_status("Word文档加载成功", "success")
            self.log_message(f"成功加载Word文档: {filename}")
            
        except Exception as e:
            self.on_document_load_error(str(e))
    
    def on_document_load_error(self, error_message: str):
        """文档加载错误回调"""
        self.log_message(f"文档加载失败: {error_message}", "ERROR")
        messagebox.showerror("加载失败", f"文档加载失败:\\n{error_message}")
        self.update_status("文档加载失败", "error")
        self.file_info_label.config(text="文件加载失败")
    
    def start_conversion(self):
        """开始转换"""
        if not self.current_document:
            messagebox.showwarning("警告", "请先加载Word文档")
            return
        
        try:
            # 显示进度卡片
            self.progress_card.pack(fill='x', pady=(0, 15), before=self.progress_card.master.winfo_children()[-1])
            
            # 启动进度跟踪
            self.progress_tracker.start()
            
            # 更新UI状态
            self.update_status("AI智能转换中...", "working")
            self.btn_convert.config(state='disabled')
            
            def process_document():
                try:
                    # 步骤1: 准备处理
                    self.progress_tracker.current_step = 0
                    time.sleep(1)
                    
                    # 步骤2: 读取文档
                    self.progress_tracker.current_step = 1
                    full_text = self.current_document['full_text']
                    time.sleep(2)
                    
                    # 步骤3: AI处理
                    self.progress_tracker.current_step = 2
                    result = self.ai_processor.process_document_to_table(full_text)
                    
                    # 步骤4: 生成表格
                    self.progress_tracker.current_step = 3
                    time.sleep(1)
                    
                    # 步骤5: 应用样式
                    self.progress_tracker.current_step = 4
                    time.sleep(1)
                    
                    self.root.after(0, self.on_conversion_completed, result)
                    
                except Exception as e:
                    self.root.after(0, self.on_conversion_error, str(e))
            
            thread = threading.Thread(target=process_document)
            thread.daemon = True
            thread.start()
            
        except Exception as e:
            self.log_message(f"转换启动失败: {str(e)}", "ERROR")
            messagebox.showerror("错误", f"转换启动失败:\\n{str(e)}")
    
    def on_conversion_completed(self, result: Dict):
        """转换完成回调"""
        try:
            # 隐藏进度卡片
            self.progress_card.pack_forget()
            self.progress_tracker.start_time = None
            
            if result['success']:
                self.current_table_data = result['table_data']
                
                # 显示表格数据
                self.display_table_data(self.current_table_data)
                
                # 启用相关按钮
                self.btn_save.config(state='normal')
                self.btn_apply.config(state='normal')
                self.btn_convert.config(state='normal')
                
                self.update_status("AI转换完成", "success")
                self.log_message("AI智能转换成功完成")
                
                # 显示AI分析结果
                if 'analysis' in result:
                    self.log_message(f"AI分析: {result['analysis']}")
                    self.update_analysis_display(result['analysis'])
                else:
                    self.update_analysis_display("AI分析完成，已生成表格数据。")
                
            else:
                error_message = result.get('error', '未知错误')
                self.log_message(f"AI转换失败: {error_message}", "ERROR")
                messagebox.showerror("转换失败", f"AI转换失败:\\n{error_message}")
                
                self.update_status("AI转换失败", "error")
                self.btn_convert.config(state='normal')
            
        except Exception as e:
            self.on_conversion_error(str(e))
    
    def on_conversion_error(self, error_message: str):
        """转换错误回调"""
        self.progress_card.pack_forget()
        self.progress_tracker.start_time = None
        
        self.log_message(f"转换过程出错: {error_message}", "ERROR")
        messagebox.showerror("转换错误", f"转换过程出错:\\n{error_message}")
        self.btn_convert.config(state='normal')
        self.update_status("转换失败", "error")
    
    def display_table_data(self, table_data: Dict):
        """显示表格数据"""
        try:
            # 隐藏空状态提示
            self.empty_state_label.place_forget()
            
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
                self.table_tree.column(col_id, width=150, minwidth=80)
            
            # 插入数据行
            for row_data in rows:
                self.table_tree.insert('', 'end', values=row_data)
            
            self.log_message(f"表格显示完成: {len(columns)}列 x {len(rows)}行")
            
        except Exception as e:
            self.log_message(f"表格显示失败: {str(e)}", "ERROR")
    
    def apply_modification(self):
        """应用AI修改"""
        modification_text = self.ai_input.get("1.0", "end-1c").strip()
        if not modification_text:
            messagebox.showwarning("警告", "请输入修改指令")
            return
        
        if not self.current_table_data:
            messagebox.showwarning("警告", "没有可修改的表格数据")
            return
        
        try:
            # 显示进度卡片和启动修改进度跟踪
            self.progress_card.pack(fill='x', pady=(0, 15), before=self.progress_card.master.winfo_children()[-1])
            self.progress_tracker.start_modification()
            
            # 更新状态
            self.update_status("AI处理修改中...", "working")
            self.btn_apply.config(state='disabled')
            
            def process_modification():
                try:
                    # 步骤1: 解析修改指令
                    self.progress_tracker.current_step = 0
                    time.sleep(1)
                    
                    # 步骤2: 分析原始文档
                    self.progress_tracker.current_step = 1
                    time.sleep(1.5)
                    
                    # 步骤3: AI智能修改
                    self.progress_tracker.current_step = 2
                    result = self.ai_processor.process_modification_request(
                        self.current_table_data, 
                        modification_text,
                        self.current_document  # 传递原始文档
                    )
                    
                    # 步骤4: 应用新样式
                    self.progress_tracker.current_step = 3
                    time.sleep(1)
                    
                    # 步骤5: 更新表格数据
                    self.progress_tracker.current_step = 4
                    time.sleep(0.5)
                    
                    if result['success']:
                        result['modification_context'] = modification_text
                    
                    self.root.after(0, self.on_modification_completed, result)
                    
                except Exception as e:
                    self.root.after(0, self.on_modification_error, str(e))
            
            thread = threading.Thread(target=process_modification)
            thread.daemon = True
            thread.start()
            
        except Exception as e:
            self.log_message(f"修改处理失败: {str(e)}", "ERROR")
            messagebox.showerror("错误", f"修改处理失败:\\n{str(e)}")
    
    def on_modification_completed(self, result: Dict):
        """修改完成回调"""
        try:
            # 隐藏进度卡片
            self.progress_card.pack_forget()
            self.progress_tracker.start_time = None
            
            if result['success']:
                self.current_table_data = result['table_data']
                
                # 保存修改上下文到自定义样式
                if 'modification_context' in result:
                    modification_context = result['modification_context']
                    
                    if not self.current_custom_styles:
                        self.current_custom_styles = self.excel_generator.style_config.copy()
                    
                    self.current_custom_styles = self.excel_generator._adjust_styles_for_modification(
                        self.current_custom_styles, 
                        modification_context
                    )
                    
                    self.log_message(f"已保存样式修改: {modification_context}")
                    
                    if 'column_alignments' in self.current_custom_styles:
                        alignment_info = self.current_custom_styles['column_alignments']
                        self.log_message(f"列对齐设置: {alignment_info}")
                        self.log_message("注意：GUI预览不显示Excel样式，请保存Excel文件查看对齐效果")
                
                # 更新表格显示
                self.display_table_data(self.current_table_data)
                
                # 更新AI分析显示
                if 'changes_made' in result:
                    analysis_text = f"修改完成：{result['changes_made']}"
                    if 'explanation' in result:
                        analysis_text += f"\n\n说明：{result['explanation']}"
                    self.update_analysis_display(analysis_text)
                
                # 清空输入框
                self.ai_input.delete("1.0", "end")
                
                self.update_status("修改应用成功", "success")
                self.log_message("表格修改成功")
                
                if 'changes_made' in result:
                    self.log_message(f"修改内容: {result['changes_made']}")
                
            else:
                error_message = result.get('error', '未知错误')
                self.log_message(f"修改失败: {error_message}", "ERROR")
                messagebox.showerror("修改失败", f"修改失败:\\n{error_message}")
                
                self.update_status("修改失败", "error")
            
            self.btn_apply.config(state='normal')
            
        except Exception as e:
            self.on_modification_error(str(e))
    
    def on_modification_error(self, error_message: str):
        """修改错误回调"""
        # 隐藏进度卡片
        self.progress_card.pack_forget()
        self.progress_tracker.start_time = None
        
        self.log_message(f"修改过程出错: {error_message}", "ERROR")
        messagebox.showerror("修改错误", f"修改过程出错:\\n{error_message}")
        self.btn_apply.config(state='normal')
        self.update_status("修改失败", "error")
    
    def save_excel(self):
        """保存Excel文件"""
        if not self.current_table_data:
            messagebox.showwarning("警告", "没有可保存的表格数据")
            return
        
        file_types = [("Excel文档", "*.xlsx"), ("Excel文档(旧版)", "*.xls"), ("所有文件", "*.*")]
        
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
            self.update_status("正在保存Excel文件...", "working")
            
            def save_file():
                try:
                    success = self.excel_generator.generate_excel(
                        self.current_table_data,
                        file_path,
                        "数据表格",
                        self.current_custom_styles
                    )
                    
                    self.root.after(0, self.on_save_completed, success, file_path)
                    
                except Exception as e:
                    self.root.after(0, self.on_save_error, str(e))
            
            thread = threading.Thread(target=save_file)
            thread.daemon = True
            thread.start()
            
        except Exception as e:
            self.log_message(f"保存启动失败: {str(e)}", "ERROR")
            messagebox.showerror("错误", f"保存启动失败:\\n{str(e)}")
    
    def on_save_completed(self, success: bool, file_path: str):
        """保存完成回调"""
        if success:
            self.current_output_path = file_path
            self.update_status("Excel文件保存成功", "success")
            self.log_message(f"Excel文件保存成功: {os.path.basename(file_path)}")
            
            if messagebox.askyesno("保存成功", f"Excel文件已保存到:\\n{file_path}\\n\\n是否现在打开文件?"):
                try:
                    os.startfile(file_path)
                except Exception as e:
                    self.log_message(f"打开文件失败: {str(e)}", "ERROR")
        else:
            self.log_message("Excel文件保存失败", "ERROR")
            messagebox.showerror("保存失败", "Excel文件保存失败")
            self.update_status("保存失败", "error")
    
    def on_save_error(self, error_message: str):
        """保存错误回调"""
        self.log_message(f"保存过程出错: {error_message}", "ERROR")
        messagebox.showerror("保存错误", f"保存过程出错:\\n{error_message}")
        self.update_status("保存失败", "error")
    
    def update_status(self, message: str, status_type: str = "info"):
        """更新状态指示器"""
        color_map = {
            "info": self.config['text_primary'],
            "success": self.config['success_color'],
            "warning": self.config['warning_color'],
            "error": self.config['danger_color'],
            "working": self.config['primary_color']
        }
        
        symbol_map = {
            "info": "●",
            "success": "●", 
            "warning": "●",
            "error": "●",
            "working": "⚡"
        }
        
        color = color_map.get(status_type, color_map['info'])
        symbol = symbol_map.get(status_type, symbol_map['info'])
        
        self.status_indicator.config(text=f"{symbol} {message}", fg=color)
    
    def log_message(self, message: str, level: str = "INFO"):
        """添加日志消息"""
        timestamp = datetime.datetime.now().strftime("%H:%M:%S")
        
        # 格式化不同级别的日志
        if level == "ERROR":
            log_entry = f"[{timestamp}] 错误: {message}\n"
        elif level == "WARNING":
            log_entry = f"[{timestamp}] 警告: {message}\n"
        else:
            log_entry = f"[{timestamp}] 信息: {message}\n"
        
        # 添加到日志消息列表
        self.log_messages.append(log_entry)
        
        # 更新日志计数
        self.update_log_count()
        
        # 如果日志窗口打开，刷新显示
        if self.log_window and self.log_window.window:
            self.log_window.refresh_logs()
        
        # 同时写入日志文件
        logger.log(getattr(logging, level), message)
    
    def show_log_window(self):
        """显示日志弹窗"""
        if not self.log_window:
            self.log_window = LogWindow(self.root, self.config, self.log_messages)
        self.log_window.show()
    
    def update_log_count(self):
        """更新日志计数显示"""
        count = len(self.log_messages)
        self.log_count_label.config(text=f"({count}条记录)")
    
    def clear_logs(self):
        """清空日志"""
        self.log_messages.clear()
        self.update_log_count()
        if self.log_window and self.log_window.window:
            self.log_window.refresh_logs()
    
    def update_analysis_display(self, analysis_text: str):
        """更新AI分析显示"""
        self.current_analysis = analysis_text
        self.analysis_text.config(state='normal')
        self.analysis_text.delete(1.0, tk.END)
        if analysis_text:
            self.analysis_text.insert(tk.END, analysis_text)
        else:
            self.analysis_text.insert(tk.END, "等待AI分析文档...")
        self.analysis_text.config(state='disabled')

# 主应用程序类 - 兼容原接口
class MainApplication(ModernUI):
    """主应用程序 - 现代化版本"""
    pass