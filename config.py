"""
配置文件 - 包含所有系统配置参数
"""

import os

# 星火X1 AI配置
SPARK_CONFIG = {
    "app_id": "87c606e7",
    "api_key": "57c041cbb30508b1c6879cefad6b00b7",
    "api_secret": "NGY0ODc3ZjhiZDhlMzc5ZjlkMmY3ZWVh",
    "websocket_url": "wss://spark-api.xf-yun.com/v1/x1",
    "domain": "x1",
    "max_tokens": 4096,
    "temperature": 0.7,
    "top_k": 5
}

# 界面配置
GUI_CONFIG = {
    "window_title": "Word转Excel AI助手 v2.0",
    "window_size": "1600x1000",
    "min_window_size": "1200x800",
    
    # 现代化配色方案
    "primary_color": "#6C63FF",      # 主要色彩 - 紫色
    "secondary_color": "#4ECDC4",    # 次要色彩 - 青色  
    "accent_color": "#45B7D1",       # 强调色 - 蓝色
    "success_color": "#27AE60",      # 成功色 - 绿色
    "warning_color": "#F39C12",      # 警告色 - 橙色
    "danger_color": "#E74C3C",       # 危险色 - 红色
    
    "background_color": "#F7F8FC",   # 背景色
    "card_color": "#FFFFFF",         # 卡片背景
    "text_primary": "#2C3E50",       # 主要文字
    "text_secondary": "#7F8C8D",     # 次要文字
    "border_color": "#E8EAED",       # 边框色
    
    # 字体配置
    "font_family": "微软雅黑",
    "font_size_large": 16,
    "font_size_medium": 12,
    "font_size_small": 10,
    
    # 动画配置
    "animation_speed": 200,          # 动画速度(ms)
    "progress_update_interval": 100  # 进度更新间隔(ms)
}

# 文件处理配置
FILE_CONFIG = {
    "supported_word_formats": [".docx", ".doc"],
    "supported_excel_formats": [".xlsx", ".xls"],
    "max_file_size_mb": 50,
    "temp_dir": os.path.join(os.getcwd(), "temp"),
    "output_dir": os.path.join(os.getcwd(), "output")
}

# 日志配置
LOG_CONFIG = {
    "log_level": "INFO",
    "log_file": "word_to_excel.log",
    "max_log_size_mb": 10,
    "backup_count": 3
}

# AI处理配置
AI_CONFIG = {
    "retry_times": 3,
    "timeout_seconds": 30,
    "chunk_size": 2000,  # 文档分块大小
    "system_prompt": """你是一个专业的文档分析专家，擅长将非结构化的Word文档内容转换为结构化的Excel表格。

请分析用户提供的文档内容，并按照以下要求输出：
1. 识别文档中可以制作成表格的信息
2. 确定合适的行列划分方式
3. 提供清晰的列标题
4. 将数据组织成表格格式

输出格式必须是JSON：
{
  "success": true,
  "table_data": {
    "columns": ["列名1", "列名2", "列名3"],
    "rows": [
      ["数据1", "数据2", "数据3"],
      ["数据4", "数据5", "数据6"]
    ]
  },
  "analysis": "对文档内容的分析说明",
  "suggestions": ["建议1", "建议2"]
}

如果无法处理，请返回：
{
  "success": false,
  "error": "错误原因",
  "suggestions": ["处理建议"]
}"""
}

# Excel样式配置
EXCEL_STYLE_CONFIG = {
    "header_style": {
        "font_bold": True,
        "font_color": "#FFFFFF",
        "bg_color": "#2E86C1",
        "border": True
    },
    "data_style": {
        "font_color": "#2C3E50",
        "bg_color": "#FFFFFF",
        "border": True,
        "alignment": "left"
    },
    "alternate_row_color": "#F8F9FA"
}