import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os
import sys

# 添加项目根目录到Python路径
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '../..')))
from src.core.format_engine import FormatProfile

class FormatOptionsWindow:
    """格式化选项配置窗口"""
    
    def __init__(self, parent, current_profile):
        """初始化格式化选项窗口
        
        Args:
            parent: 父窗口
            current_profile: 当前配置文件
        """
        self.window = tk.Toplevel(parent)
        self.window.title("格式化选项")
        self.window.geometry("800x600")
        self.window.resizable(True, True)
        self.window.transient(parent)  # 使窗口成为父窗口的临时窗口
        self.window.grab_set()  # 模态窗口
        
        self.current_profile = current_profile
        self.result = None
        
        # 创建主框架
        self.main_frame = ttk.Frame(self.window, padding="10")
        self.main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 创建选项卡
        self.notebook = ttk.Notebook(self.main_frame)
        self.notebook.pack(fill=tk.BOTH, expand=True, pady=5)
        
        # 创建文本格式选项卡
        self.text_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.text_frame, text="文本格式")
        self.create_text_format_options()
        
        # 创建段落格式选项卡
        self.paragraph_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.paragraph_frame, text="段落格式")
        self.create_paragraph_format_options()
        
        # 创建标题格式选项卡
        self.heading_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.heading_frame, text="标题格式")
        self.create_heading_format_options()
        
        # 创建页面设置选项卡
        self.page_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.page_frame, text="页面设置")
        self.create_page_format_options()
        
        # 创建表格格式选项卡
        self.table_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.table_frame, text="表格格式")
        self.create_table_format_options()
        
        # 创建其他选项选项卡
        self.other_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.other_frame, text="其他选项")
        self.create_other_options()
        
        # 创建按钮区域
        self.button_frame = ttk.Frame(self.main_frame)
        self.button_frame.pack(fill=tk.X, pady=10)
        
        # 导入/导出按钮
        ttk.Button(self.button_frame, text="导入配置", command=self.import_config).pack(side=tk.LEFT, padx=5)
        ttk.Button(self.button_frame, text="导出配置", command=self.export_config).pack(side=tk.LEFT, padx=5)
        
        # 保存/重置/取消按钮
        ttk.Button(self.button_frame, text="保存", command=self.save).pack(side=tk.RIGHT, padx=5)
        ttk.Button(self.button_frame, text="重置", command=self.reset).pack(side=tk.RIGHT, padx=5)
        ttk.Button(self.button_frame, text="取消", command=self.cancel).pack(side=tk.RIGHT, padx=5)
        
        # 加载当前配置
        self.load_profile()
    
    def create_text_format_options(self):
        """创建文本格式选项"""
        text_frame = ttk.LabelFrame(self.text_frame, text="文本格式设置", padding="10")
        text_frame.pack(fill=tk.X, pady=5)
        
        # 字体
        font_frame = ttk.Frame(text_frame)
        font_frame.pack(fill=tk.X, pady=5)
        ttk.Label(font_frame, text="字体:", width=10).pack(side=tk.LEFT, padx=5)
        self.font_var = tk.StringVar()
        font_combo = ttk.Combobox(font_frame, textvariable=self.font_var, 
                                 values=["宋体", "微软雅黑", "Arial", "Times New Roman"])
        font_combo.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        
        # 字号
        size_frame = ttk.Frame(text_frame)
        size_frame.pack(fill=tk.X, pady=5)
        ttk.Label(size_frame, text="字号:", width=10).pack(side=tk.LEFT, padx=5)
        self.font_size_var = tk.StringVar()
        size_combo = ttk.Combobox(size_frame, textvariable=self.font_size_var, 
                                  values=["8", "9", "10", "11", "12", "14", "16", "18", "20"])
        size_combo.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        
        # 颜色
        color_frame = ttk.Frame(text_frame)
        color_frame.pack(fill=tk.X, pady=5)
        ttk.Label(color_frame, text="颜色:", width=10).pack(side=tk.LEFT, padx=5)
        self.font_color_var = tk.StringVar()
        color_combo = ttk.Combobox(color_frame, textvariable=self.font_color_var, 
                                   values=["自动", "黑色", "红色", "蓝色", "绿色"])
        color_combo.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        
        # 行距
        line_spacing_frame = ttk.Frame(text_frame)
        line_spacing_frame.pack(fill=tk.X, pady=5)
        ttk.Label(line_spacing_frame, text="行距:", width=10).pack(side=tk.LEFT, padx=5)
        self.line_spacing_var = tk.StringVar()
        line_spacing_combo = ttk.Combobox(line_spacing_frame, textvariable=self.line_spacing_var, 
                                         values=["单倍行距", "1.5倍行距", "2倍行距"])
        line_spacing_combo.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
    
    def create_paragraph_format_options(self):
        """创建段落格式选项"""
        paragraph_frame = ttk.LabelFrame(self.paragraph_frame, text="段落格式设置", padding="10")
        paragraph_frame.pack(fill=tk.X, pady=5)
        
        # 对齐方式
        align_frame = ttk.Frame(paragraph_frame)
        align_frame.pack(fill=tk.X, pady=5)
        ttk.Label(align_frame, text="对齐方式:", width=10).pack(side=tk.LEFT, padx=5)
        self.align_var = tk.StringVar()
        align_combo = ttk.Combobox(align_frame, textvariable=self.align_var, 
                                  values=["左对齐", "居中对齐", "右对齐", "两端对齐"])
        align_combo.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        
        # 首行缩进
        indent_frame = ttk.Frame(paragraph_frame)
        indent_frame.pack(fill=tk.X, pady=5)
        ttk.Label(indent_frame, text="首行缩进:", width=10).pack(side=tk.LEFT, padx=5)
        self.first_line_indent_var = tk.StringVar()
        ttk.Entry(indent_frame, textvariable=self.first_line_indent_var).pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        ttk.Label(indent_frame, text="字符").pack(side=tk.LEFT, padx=5)
        
        # 段落间距
        spacing_frame = ttk.Frame(paragraph_frame)
        spacing_frame.pack(fill=tk.X, pady=5)
        
        # 段前间距
        before_frame = ttk.Frame(spacing_frame)
        before_frame.pack(fill=tk.X, pady=2)
        ttk.Label(before_frame, text="段前间距:", width=10).pack(side=tk.LEFT, padx=5)
        self.space_before_var = tk.StringVar()
        ttk.Entry(before_frame, textvariable=self.space_before_var).pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        ttk.Label(before_frame, text="磅").pack(side=tk.LEFT, padx=5)
        
        # 段后间距
        after_frame = ttk.Frame(spacing_frame)
        after_frame.pack(fill=tk.X, pady=2)
        ttk.Label(after_frame, text="段后间距:", width=10).pack(side=tk.LEFT, padx=5)
        self.space_after_var = tk.StringVar()
        ttk.Entry(after_frame, textvariable=self.space_after_var).pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        ttk.Label(after_frame, text="磅").pack(side=tk.LEFT, padx=5)
    
    def create_heading_format_options(self):
        """创建标题格式选项"""
        heading_frame = ttk.LabelFrame(self.heading_frame, text="标题格式设置", padding="10")
        heading_frame.pack(fill=tk.X, pady=5)
        
        # 一级标题
        level1_frame = ttk.LabelFrame(heading_frame, text="一级标题", padding="10")
        level1_frame.pack(fill=tk.X, pady=5)
        
        font1_frame = ttk.Frame(level1_frame)
        font1_frame.pack(fill=tk.X, pady=2)
        ttk.Label(font1_frame, text="字体:", width=10).pack(side=tk.LEFT, padx=5)
        self.heading1_font_var = tk.StringVar()
        font1_combo = ttk.Combobox(font1_frame, textvariable=self.heading1_font_var, 
                                  values=["宋体", "微软雅黑", "Arial", "Times New Roman"])
        font1_combo.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        
        size1_frame = ttk.Frame(level1_frame)
        size1_frame.pack(fill=tk.X, pady=2)
        ttk.Label(size1_frame, text="字号:", width=10).pack(side=tk.LEFT, padx=5)
        self.heading1_size_var = tk.StringVar()
        size1_combo = ttk.Combobox(size1_frame, textvariable=self.heading1_size_var, 
                                   values=["14", "16", "18", "20", "22", "24"])
        size1_combo.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        
        # 二级标题
        level2_frame = ttk.LabelFrame(heading_frame, text="二级标题", padding="10")
        level2_frame.pack(fill=tk.X, pady=5)
        
        font2_frame = ttk.Frame(level2_frame)
        font2_frame.pack(fill=tk.X, pady=2)
        ttk.Label(font2_frame, text="字体:", width=10).pack(side=tk.LEFT, padx=5)
        self.heading2_font_var = tk.StringVar()
        font2_combo = ttk.Combobox(font2_frame, textvariable=self.heading2_font_var, 
                                  values=["宋体", "微软雅黑", "Arial", "Times New Roman"])
        font2_combo.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        
        size2_frame = ttk.Frame(level2_frame)
        size2_frame.pack(fill=tk.X, pady=2)
        ttk.Label(size2_frame, text="字号:", width=10).pack(side=tk.LEFT, padx=5)
        self.heading2_size_var = tk.StringVar()
        size2_combo = ttk.Combobox(size2_frame, textvariable=self.heading2_size_var, 
                                   values=["12", "14", "16", "18", "20"])
        size2_combo.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        
        # 三级标题
        level3_frame = ttk.LabelFrame(heading_frame, text="三级标题", padding="10")
        level3_frame.pack(fill=tk.X, pady=5)
        
        font3_frame = ttk.Frame(level3_frame)
        font3_frame.pack(fill=tk.X, pady=2)
        ttk.Label(font3_frame, text="字体:", width=10).pack(side=tk.LEFT, padx=5)
        self.heading3_font_var = tk.StringVar()
        font3_combo = ttk.Combobox(font3_frame, textvariable=self.heading3_font_var, 
                                  values=["宋体", "微软雅黑", "Arial", "Times New Roman"])
        font3_combo.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        
        size3_frame = ttk.Frame(level3_frame)
        size3_frame.pack(fill=tk.X, pady=2)
        ttk.Label(size3_frame, text="字号:", width=10).pack(side=tk.LEFT, padx=5)
        self.heading3_size_var = tk.StringVar()
        size3_combo = ttk.Combobox(size3_frame, textvariable=self.heading3_size_var, 
                                   values=["10", "12", "14", "16"])
        size3_combo.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
    
    def create_page_format_options(self):
        """创建页面设置选项"""
        page_frame = ttk.LabelFrame(self.page_frame, text="页面设置", padding="10")
        page_frame.pack(fill=tk.X, pady=5)
        
        # 纸张大小
        paper_frame = ttk.Frame(page_frame)
        paper_frame.pack(fill=tk.X, pady=5)
        ttk.Label(paper_frame, text="纸张大小:", width=10).pack(side=tk.LEFT, padx=5)
        self.paper_size_var = tk.StringVar()
        paper_combo = ttk.Combobox(paper_frame, textvariable=self.paper_size_var, 
                                  values=["A4", "A3", "B4", "B5", "信纸"])
        paper_combo.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        
        # 页边距
        margin_frame = ttk.LabelFrame(page_frame, text="页边距", padding="10")
        margin_frame.pack(fill=tk.X, pady=5)
        
        top_frame = ttk.Frame(margin_frame)
        top_frame.pack(fill=tk.X, pady=2)
        ttk.Label(top_frame, text="上:", width=10).pack(side=tk.LEFT, padx=5)
        self.margin_top_var = tk.StringVar()
        ttk.Entry(top_frame, textvariable=self.margin_top_var).pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        ttk.Label(top_frame, text="厘米").pack(side=tk.LEFT, padx=5)
        
        bottom_frame = ttk.Frame(margin_frame)
        bottom_frame.pack(fill=tk.X, pady=2)
        ttk.Label(bottom_frame, text="下:", width=10).pack(side=tk.LEFT, padx=5)
        self.margin_bottom_var = tk.StringVar()
        ttk.Entry(bottom_frame, textvariable=self.margin_bottom_var).pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        ttk.Label(bottom_frame, text="厘米").pack(side=tk.LEFT, padx=5)
        
        left_frame = ttk.Frame(margin_frame)
        left_frame.pack(fill=tk.X, pady=2)
        ttk.Label(left_frame, text="左:", width=10).pack(side=tk.LEFT, padx=5)
        self.margin_left_var = tk.StringVar()
        ttk.Entry(left_frame, textvariable=self.margin_left_var).pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        ttk.Label(left_frame, text="厘米").pack(side=tk.LEFT, padx=5)
        
        right_frame = ttk.Frame(margin_frame)
        right_frame.pack(fill=tk.X, pady=2)
        ttk.Label(right_frame, text="右:", width=10).pack(side=tk.LEFT, padx=5)
        self.margin_right_var = tk.StringVar()
        ttk.Entry(right_frame, textvariable=self.margin_right_var).pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        ttk.Label(right_frame, text="厘米").pack(side=tk.LEFT, padx=5)
    
    def create_table_format_options(self):
        """创建表格格式选项"""
        table_frame = ttk.LabelFrame(self.table_frame, text="表格格式设置", padding="10")
        table_frame.pack(fill=tk.X, pady=5)
        
        # 字体
        font_frame = ttk.Frame(table_frame)
        font_frame.pack(fill=tk.X, pady=5)
        ttk.Label(font_frame, text="字体:", width=10).pack(side=tk.LEFT, padx=5)
        self.table_font_var = tk.StringVar()
        font_combo = ttk.Combobox(font_frame, textvariable=self.table_font_var, 
                                 values=["宋体", "微软雅黑", "Arial", "Times New Roman", "黑体", "楷体_GB2312", "仿宋_GB2312"])
        font_combo.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        
        # 字号
        size_frame = ttk.Frame(table_frame)
        size_frame.pack(fill=tk.X, pady=5)
        ttk.Label(size_frame, text="字号:", width=10).pack(side=tk.LEFT, padx=5)
        self.table_font_size_var = tk.StringVar()
        size_combo = ttk.Combobox(size_frame, textvariable=self.table_font_size_var, 
                                  values=["8", "9", "10", "11", "12", "14", "16", "18", "20", "22", "24"])
        size_combo.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        
        # 对齐方式
        align_frame = ttk.Frame(table_frame)
        align_frame.pack(fill=tk.X, pady=5)
        ttk.Label(align_frame, text="对齐方式:", width=10).pack(side=tk.LEFT, padx=5)
        self.table_align_var = tk.StringVar()
        align_combo = ttk.Combobox(align_frame, textvariable=self.table_align_var, 
                                  values=["左对齐", "居中对齐", "右对齐"])
        align_combo.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        
        # 边框
        border_frame = ttk.Frame(table_frame)
        border_frame.pack(fill=tk.X, pady=5)
        ttk.Label(border_frame, text="边框:", width=10).pack(side=tk.LEFT, padx=5)
        self.table_border_var = tk.StringVar()
        border_combo = ttk.Combobox(border_frame, textvariable=self.table_border_var, 
                                   values=["无边框", "所有边框", "外框", "内框"])
        border_combo.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
    
    def create_other_options(self):
        """创建其他选项"""
        other_frame = ttk.LabelFrame(self.other_frame, text="其他选项", padding="10")
        other_frame.pack(fill=tk.X, pady=5)
        
        # 启用附件格式化
        attachment_frame = ttk.Frame(other_frame)
        attachment_frame.pack(fill=tk.X, pady=5)
        self.enable_attachment_var = tk.BooleanVar()
        ttk.Checkbutton(attachment_frame, text="启用附件格式化", variable=self.enable_attachment_var).pack(side=tk.LEFT, padx=5)
        
        # 自动设置大纲级别
        outline_frame = ttk.Frame(other_frame)
        outline_frame.pack(fill=tk.X, pady=5)
        self.auto_outline_var = tk.BooleanVar()
        ttk.Checkbutton(outline_frame, text="自动设置大纲级别 (用于生成导航目录)", variable=self.auto_outline_var).pack(side=tk.LEFT, padx=5)
    
    def load_profile(self):
        """加载当前配置"""
        if not self.current_profile:
            return
        
        # 文本格式
        if 'text' in self.current_profile:
            text_config = self.current_profile['text']
            self.font_var.set(text_config.get('font_name', '仿宋_GB2312'))
            self.font_size_var.set(str(text_config.get('font_size', 16)))
            self.font_color_var.set(text_config.get('font_color', '黑色'))
            self.line_spacing_var.set(text_config.get('line_spacing', '单倍行距'))
        
        # 段落格式
        if 'paragraph' in self.current_profile:
            para_config = self.current_profile['paragraph']
            align_map = {
                0: '左对齐',
                1: '居中对齐',
                2: '右对齐',
                3: '两端对齐'
            }
            alignment = para_config.get('alignment', 0)
            self.align_var.set(align_map.get(alignment, '左对齐'))
            self.first_line_indent_var.set(str(para_config.get('first_line_indent', 0)))
            self.space_before_var.set(str(para_config.get('space_before', 0)))
            self.space_after_var.set(str(para_config.get('space_after', 0)))
        
        # 标题格式
        if 'heading' in self.current_profile:
            headings_config = self.current_profile['heading']
            self.heading1_font_var.set(headings_config.get('heading1_font', '黑体'))
            self.heading1_size_var.set(str(headings_config.get('heading1_size', 16)))
            self.heading2_font_var.set(headings_config.get('heading2_font', '楷体_GB2312'))
            self.heading2_size_var.set(str(headings_config.get('heading2_size', 16)))
            self.heading3_font_var.set(headings_config.get('heading3_font', '仿宋_GB2312'))
            self.heading3_size_var.set(str(headings_config.get('heading3_size', 16)))
        
        # 页面设置
        if 'page' in self.current_profile:
            page_config = self.current_profile['page']
            self.paper_size_var.set(page_config.get('paper_size', 'A4'))
            # 转换为厘米
            self.margin_top_var.set(str(round(page_config.get('margin_top', 3.7/2.54) * 2.54, 1)))
            self.margin_bottom_var.set(str(round(page_config.get('margin_bottom', 3.5/2.54) * 2.54, 1)))
            self.margin_left_var.set(str(round(page_config.get('margin_left', 2.8/2.54) * 2.54, 1)))
            self.margin_right_var.set(str(round(page_config.get('margin_right', 2.6/2.54) * 2.54, 1)))
        
        # 表格格式
        if 'table' in self.current_profile:
            table_config = self.current_profile['table']
            self.table_font_var.set(table_config.get('font_name', '黑体'))
            self.table_font_size_var.set(str(table_config.get('font_size', 14)))
            align_map = {
                0: '左对齐',
                1: '居中对齐',
                2: '右对齐'
            }
            alignment = table_config.get('alignment', 1)
            self.table_align_var.set(align_map.get(alignment, '居中对齐'))
            self.table_border_var.set(table_config.get('border', '所有边框'))
        
        # 其他选项
        if 'other' in self.current_profile:
            other_config = self.current_profile['other']
            self.enable_attachment_var.set(other_config.get('enable_attachment_formatting', False))
            self.auto_outline_var.set(other_config.get('auto_outline_level', False))
    
    def save(self):
        """保存配置"""
        # 构建配置字典
        align_map = {
            '左对齐': 0,
            '居中对齐': 1,
            '右对齐': 2,
            '两端对齐': 3
        }
        
        self.result = {
            'text': {
                'font_name': self.font_var.get(),
                'font_size': int(self.font_size_var.get())
                # 移除font_color，避免传递字符串颜色值
            },
            'paragraph': {
                'alignment': align_map.get(self.align_var.get(), 0),
                'line_spacing': self.line_spacing_var.get(),
                'first_line_indent': int(self.first_line_indent_var.get()),
                'space_before': int(self.space_before_var.get()),
                'space_after': int(self.space_after_var.get())
            },
            'heading': {
                'heading1_font': self.heading1_font_var.get(),
                'heading1_size': int(self.heading1_size_var.get()),
                'heading2_font': self.heading2_font_var.get(),
                'heading2_size': int(self.heading2_size_var.get()),
                'heading3_font': self.heading3_font_var.get(),
                'heading3_size': int(self.heading3_size_var.get())
            },
            'page': {
                'paper_size': self.paper_size_var.get(),
                'margin_top': float(self.margin_top_var.get()) / 2.54,  # 转换为英寸
                'margin_bottom': float(self.margin_bottom_var.get()) / 2.54,
                'margin_left': float(self.margin_left_var.get()) / 2.54,
                'margin_right': float(self.margin_right_var.get()) / 2.54,
                'footer_distance': 2.5 / 2.54  # 固定页脚距
            },
            'table': {
                'font_name': self.table_font_var.get(),
                'font_size': int(self.table_font_size_var.get()),
                'alignment': align_map.get(self.table_align_var.get(), 1)
                # 移除border，避免传递未使用的参数
            },
            'other': {
                'enable_attachment_formatting': self.enable_attachment_var.get(),
                'auto_outline_level': self.auto_outline_var.get()
            }
        }
        
        self.window.destroy()
    
    def import_config(self):
        """导入配置"""
        file_path = filedialog.askopenfilename(
            title="导入配置文件",
            filetypes=[("JSON文件", "*.json"), ("所有文件", "*.*")]
        )
        
        if file_path:
            try:
                config = FormatProfile.load_from_json(file_path)
                self.current_profile = config
                self.load_profile()
                messagebox.showinfo("成功", "配置导入成功！")
            except Exception as e:
                messagebox.showerror("错误", f"导入失败: {str(e)}")
    
    def export_config(self):
        """导出配置"""
        file_path = filedialog.asksaveasfilename(
            title="导出配置文件",
            defaultextension=".json",
            filetypes=[("JSON文件", "*.json"), ("所有文件", "*.*")]
        )
        
        if file_path:
            try:
                # 先保存当前配置
                self.save()
                if self.result:
                    FormatProfile.save_to_json(self.result, file_path)
                    messagebox.showinfo("成功", "配置导出成功！")
                    # 重新打开窗口
                    self.window.deiconify()
            except Exception as e:
                messagebox.showerror("错误", f"导出失败: {str(e)}")
                # 重新打开窗口
                self.window.deiconify()
    
    def reset(self):
        """重置配置"""
        self.load_profile()
    
    def cancel(self):
        """取消操作"""
        self.result = None
        self.window.destroy()
    
    def get_result(self):
        """获取配置结果
        
        Returns:
            dict: 配置字典，如果用户取消则返回None
        """
        return self.result