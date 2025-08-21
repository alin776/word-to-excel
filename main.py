"""
Word转Excel AI助手 - 主程序入口
"""

import sys
import os
import logging
import tkinter as tk
from tkinter import messagebox

# 添加模块路径
sys.path.append(os.path.dirname(__file__))

from modules.modern_ui_interface import MainApplication
from config import LOG_CONFIG

def setup_logging():
    """设置日志"""
    logging.basicConfig(
        level=getattr(logging, LOG_CONFIG['log_level']),
        format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
        handlers=[
            logging.FileHandler(LOG_CONFIG['log_file'], encoding='utf-8'),
            logging.StreamHandler(sys.stdout)
        ]
    )

def main():
    """主函数"""
    try:
        # 设置日志
        setup_logging()
        logger = logging.getLogger(__name__)
        logger.info("启动Word转Excel AI助手")
        
        # 创建主窗口
        root = tk.Tk()
        
        # 设置异常处理
        def handle_exception(exc_type, exc_value, exc_traceback):
            if issubclass(exc_type, KeyboardInterrupt):
                sys.__excepthook__(exc_type, exc_value, exc_traceback)
                return
            
            logger.error("未捕获的异常", exc_info=(exc_type, exc_value, exc_traceback))
            messagebox.showerror(
                "程序错误", 
                f"程序遇到未预期的错误:\n{exc_type.__name__}: {exc_value}"
            )
        
        sys.excepthook = handle_exception
        
        # 创建应用实例
        app = MainApplication(root)
        
        # 启动主循环
        logger.info("启动GUI主循环")
        root.mainloop()
        
    except Exception as e:
        logging.error(f"程序启动失败: {str(e)}")
        messagebox.showerror("启动错误", f"程序启动失败:\n{str(e)}")
        sys.exit(1)

if __name__ == "__main__":
    main()