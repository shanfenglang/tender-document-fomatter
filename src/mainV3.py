#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os
import sys
from typing import List

# 添加项目根目录到Python路径
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

from src.ui.main_window import MainWindow
from src.core.numbering_engine import NumberingEngine
from src.core.document_processor import DocumentProcessor
from docx import Document
import logging

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s [%(levelname)s] %(message)s')
logger = logging.getLogger(__name__)

class EnhancedMainWindow(MainWindow):
    """增强版主窗口，添加大纲级别与样式级别同步功能"""

    def __init__(self, root):
        """初始化增强版主窗口

        Args:
            root: tkinter根窗口
        """
        super().__init__(root)

        # 不再添加UI上的同步按钮，同步功能将在后台自动执行
        # 为文件选择按钮绑定新的回调函数，使其在选中文件后自动执行大纲与样式同步
        # 由于父类中按钮是直接创建的，没有保存引用，我们需要重新配置按钮
        self._setup_file_selection_integration()

    def _setup_file_selection_integration(self):
        """设置文件选择集成，以便在选择文件后自动执行同步"""
        # 保存原始的select_files方法引用
        original_select_files = self.select_files
        original_select_folder = self.select_folder

        # 重新定义select_files方法，使其在选择文件后自动同步
        def new_select_files():
            original_select_files()
            if self.selected_files:
                self.auto_sync_outline_and_style_levels()

        def new_select_folder():
            original_select_folder()
            if self.selected_files:
                self.auto_sync_outline_and_style_levels()

        # 替换方法
        self.select_files = new_select_files
        self.select_folder = new_select_folder
    
    def select_and_sync_files(self):
        """选择文件并自动执行大纲与样式同步"""
        # 调用父类的方法选择文件
        self.select_files()

        # 如果选择了文件，则自动执行同步功能
        if self.selected_files:
            self.auto_sync_outline_and_style_levels()

    def auto_sync_outline_and_style_levels(self):
        """自动同步大纲与样式级别（默认配置）"""
        if not self.selected_files:
            return

        try:
            # 定义默认的自定义规则，用于解决特定标题的级别问题
            default_custom_rules = {
                '项目需求理解': 2,
                '项目服务方案': 2,
                '项目概况': 2,
                '项目目标': 2,
                '项目测评对象': 2,
                '测评技术要求': 2,
                '测评工作概述': 3,
                '测评标准': 3,
                '测评原则': 3,
                '测评手段': 3,
                '测评方法': 3,
                '测评工具': 3,
                '渗透测试': 3,
                '漏洞扫描': 3,
                '风险和规避': 3,
                '配合资源要求': 3,
                '项目测评指标': 3,
                '二级系统测评内容说明': 3,
                '三级系统测评内容说明': 3,
                '测评指标（三级）': 3,
                '测评指标（二级）': 3,
                '项目经理资质': 2,
                '项目成员资质': 2,
            }

            success_count = 0
            for file_path in self.selected_files:
                # 加载文档
                processor = DocumentProcessor()
                if not processor.load_document(file_path):
                    logger.error(f"无法加载文档: {file_path}")
                    continue

                document = processor.get_document()

                # 创建编号引擎
                numbering_engine = NumberingEngine(document)

                # 执行同步操作，使用默认的自定义规则
                numbering_engine.sync_outline_and_style_levels(custom_level_rules=default_custom_rules)

                # 保存文档
                saved_path = processor.save_document()
                logger.info(f"已保存同步后的文档: {saved_path}")
                success_count += 1

            logger.info(f"自动同步完成，成功处理了 {success_count} 个文档")
        except Exception as e:
            error_msg = f"自动同步操作失败：{str(e)}"
            logger.error(error_msg)


class CustomRuleDialog:
    """自定义规则对话框"""

    def __init__(self, parent):
        """初始化自定义规则对话框

        Args:
            parent: 父窗口
        """
        self.parent = parent
        self.window = tk.Toplevel(parent)
        self.window.title("自定义规则")
        self.window.geometry("500x400")
        self.window.resizable(False, False)

        # 设置模态窗口
        self.window.transient(parent)
        self.window.grab_set()

        # 结果存储
        self.result = None

        # 创建界面
        self.create_widgets()

    def create_widgets(self):
        """创建界面组件"""
        # 标题
        title_label = ttk.Label(self.window, text="请输入自定义规则", font=("Arial", 12, "bold"))
        title_label.pack(pady=10)

        # 规则输入框架
        input_frame = ttk.Frame(self.window)
        input_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)

        # 说明
        instruction_label = ttk.Label(input_frame, text="输入格式：关键词=级别 (每行一个规则)", font=("Arial", 10))
        instruction_label.pack(anchor=tk.W, pady=(0, 10))

        # 规则输入文本框
        text_frame = ttk.Frame(input_frame)
        text_frame.pack(fill=tk.BOTH, expand=True)

        self.text_widget = tk.Text(text_frame, height=10, width=50, font=("Arial", 10))
        text_scrollbar = ttk.Scrollbar(text_frame, orient=tk.VERTICAL, command=self.text_widget.yview)
        self.text_widget.configure(yscrollcommand=text_scrollbar.set)

        self.text_widget.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        text_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 示例规则
        example_rules = [
            "项目需求理解=2",
            "项目服务方案=2",
            "项目概况=2",
            "项目目标=2",
            "项目实施方案=1"
        ]
        example_text = "\n".join(example_rules)
        self.text_widget.insert(tk.END, example_text)

        # 按钮框架
        button_frame = ttk.Frame(self.window)
        button_frame.pack(fill=tk.X, padx=20, pady=20)

        # 确认按钮
        ttk.Button(
            button_frame,
            text="确定",
            command=self.confirm,
            width=10
        ).pack(side=tk.RIGHT, padx=5)

        # 取消按钮
        ttk.Button(
            button_frame,
            text="取消",
            command=self.cancel,
            width=10
        ).pack(side=tk.RIGHT, padx=5)

    def confirm(self):
        """确认输入的规则"""
        try:
            # 解析输入的规则
            text_content = self.text_widget.get(1.0, tk.END).strip()
            if not text_content:
                self.result = {}
                self.window.destroy()
                return

            rules = {}
            for line in text_content.split('\n'):
                line = line.strip()
                if not line or '=' not in line:
                    continue

                parts = line.split('=', 1)
                if len(parts) != 2:
                    continue

                keyword = parts[0].strip()
                try:
                    level = int(parts[1].strip())
                    if 1 <= level <= 9:  # Word标题级别范围
                        rules[keyword] = level
                    else:
                        messagebox.showwarning("警告", f"级别必须在1-9之间：{line}")
                except ValueError:
                    messagebox.showwarning("警告", f"无效的级别：{line}")

            self.result = rules
            self.window.destroy()
        except Exception as e:
            error_msg = f"解析规则失败：{str(e)}"
            logger.error(error_msg)
            messagebox.showerror("错误", error_msg)

    def cancel(self):
        """取消操作"""
        self.result = None
        self.window.destroy()


def main():
    """主函数"""
    # 创建根窗口
    root = tk.Tk()

    # 设置窗口样式
    style = ttk.Style()
    style.configure('Accent.TButton', foreground='white', background='#0078d7')

    # 创建主窗口
    app = EnhancedMainWindow(root)

    # 启动主循环
    root.mainloop()


if __name__ == "__main__":
    main()