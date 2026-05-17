import tkinter as tk
from tkinter import ttk
import os
import sys

# 添加项目根目录到Python路径
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '../..')))

class ProgressWindow:
    """处理进度显示窗口"""
    
    def __init__(self, parent, total_files):
        """初始化进度窗口
        
        Args:
            parent: 父窗口
            total_files: 总文件数
        """
        self.window = tk.Toplevel(parent)
        self.window.title("处理进度")
        self.window.geometry("600x300")
        self.window.resizable(True, True)
        self.window.transient(parent)  # 使窗口成为父窗口的临时窗口
        self.window.grab_set()  # 模态窗口
        
        self.total_files = total_files
        self.current_file = ""
        
        # 创建主框架
        self.main_frame = ttk.Frame(self.window, padding="10")
        self.main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 创建进度条
        self.progress_frame = ttk.LabelFrame(self.main_frame, text="处理进度", padding="10")
        self.progress_frame.pack(fill=tk.X, pady=5)
        
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(self.progress_frame, variable=self.progress_var, maximum=100)
        self.progress_bar.pack(fill=tk.X, pady=5)
        
        # 进度文本
        self.progress_text_var = tk.StringVar(value="准备开始处理...")
        ttk.Label(self.progress_frame, textvariable=self.progress_text_var).pack(fill=tk.X, pady=5)
        
        # 当前处理文件
        self.file_frame = ttk.LabelFrame(self.main_frame, text="当前处理文件", padding="10")
        self.file_frame.pack(fill=tk.X, pady=5)
        
        self.file_text = tk.Text(self.file_frame, height=3, wrap=tk.WORD)
        self.file_text.pack(fill=tk.BOTH, expand=True)
        self.file_text.config(state=tk.DISABLED)
        
        # 错误信息
        self.error_frame = ttk.LabelFrame(self.main_frame, text="错误信息", padding="10")
        self.error_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        
        self.error_text = tk.Text(self.error_frame, height=5, wrap=tk.WORD)
        self.error_text.pack(fill=tk.BOTH, expand=True)
        self.error_text.config(state=tk.DISABLED)
        
        # 按钮区域
        self.button_frame = ttk.Frame(self.main_frame)
        self.button_frame.pack(fill=tk.X, pady=10)
        
        self.cancel_button = ttk.Button(self.button_frame, text="取消", command=self.cancel)
        self.cancel_button.pack(side=tk.RIGHT, padx=5)
        
        # 取消标志
        self.cancelled = False
    
    def update_progress(self, current, total):
        """更新进度
        
        Args:
            current: 当前处理的文件数
            total: 总文件数
        """
        progress = (current / total) * 100
        self.progress_var.set(progress)
        self.progress_text_var.set(f"处理中... {current}/{total} ({progress:.1f}%)")
        self.window.update()  # 强制更新界面
    
    def update_current_file(self, file_path):
        """更新当前处理的文件
        
        Args:
            file_path: 当前处理的文件路径
        """
        self.current_file = file_path
        self.file_text.config(state=tk.NORMAL)
        self.file_text.delete(1.0, tk.END)
        self.file_text.insert(tk.END, file_path)
        self.file_text.config(state=tk.DISABLED)
        self.window.update()  # 强制更新界面
    
    def update_error(self, file_path, error_message):
        """更新错误信息
        
        Args:
            file_path: 出错的文件路径
            error_message: 错误信息
        """
        self.error_text.config(state=tk.NORMAL)
        self.error_text.insert(tk.END, f"文件: {file_path}\n错误: {error_message}\n\n")
        self.error_text.config(state=tk.DISABLED)
        self.window.update()  # 强制更新界面
    
    def cancel(self):
        """取消处理"""
        self.cancelled = True
        self.progress_text_var.set("正在取消处理...")
        self.window.update()  # 强制更新界面
    
    def is_cancelled(self):
        """检查是否取消
        
        Returns:
            bool: 是否已取消
        """
        return self.cancelled
    
    def close(self):
        """关闭窗口"""
        self.window.destroy()