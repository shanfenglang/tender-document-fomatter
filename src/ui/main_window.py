import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os
import sys
from typing import List

# 添加项目根目录到Python路径
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '../..')))

class MainWindow:
    """主窗口"""
    
    def __init__(self, root):
        """初始化主窗口
        
        Args:
            root: tkinter根窗口
        """
        self.root = root
        self.root.title("Word格式化工具")
        self.root.geometry("900x800")  # 进一步增加窗口高度
        self.root.resizable(True, True)
        
        # 设置现代主题
        self.setup_theme()
        
        # 选择的文件列表
        self.selected_files = []
        
        # 创建主框架和滚动条
        main_container = ttk.Frame(self.root)
        main_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # 创建滚动条
        scrollbar = ttk.Scrollbar(main_container, orient=tk.VERTICAL)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 创建主框架
        self.main_frame = ttk.Frame(main_container)
        self.main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 配置滚动条
        canvas = tk.Canvas(self.main_frame, yscrollcommand=scrollbar.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=canvas.yview)
        
        # 创建内容框架
        content_frame = ttk.Frame(canvas)
        canvas.create_window((0, 0), window=content_frame, anchor=tk.NW)
        
        # 当内容变化时更新滚动区域
        def update_scrollregion():
            canvas.update_idletasks()
            canvas.config(scrollregion=canvas.bbox("all"))
        
        content_frame.bind("<Configure>", lambda e: update_scrollregion())
        
        # 保存内容框架引用
        self.main_frame = content_frame
        
        # 创建各个区域
        self.create_file_selection_area()
        self.create_format_options_area()
        self.create_numbering_options_area()
        # 禁用输出选项区域的显示
        # self.create_output_options_area()
        self.create_action_buttons()
        
        # 确保窗口大小适合所有内容
        self.root.update_idletasks()
        min_width = self.root.winfo_reqwidth()
        min_height = self.root.winfo_reqheight()
        self.root.minsize(min_width, min_height)
    
    def setup_theme(self):
        """设置界面主题"""
        # 创建现代样式
        style = ttk.Style()
        
        # 设置主题颜色
        primary_color = "#4CAF50"
        secondary_color = "#2196F3"
        accent_color = "#FF9800"
        background_color = "#F5F5F5"
        text_color = "#333333"
        
        # 配置样式
        style.theme_use("clam")
        
        # 配置框架样式
        style.configure(
            "TFrame",
            background=background_color
        )
        
        # 配置标签样式
        style.configure(
            "TLabel",
            background=background_color,
            foreground=text_color,
            font=("Segoe UI", 10)
        )
        
        # 配置按钮样式
        style.configure(
            "TButton",
            background=primary_color,
            foreground="white",
            font=("Segoe UI", 10, "bold"),
            padding=6
        )
        
        # 配置悬停效果
        style.map(
            "TButton",
            background=[("active", secondary_color)],
            foreground=[("active", "white")]
        )
        
        # 配置标签框架样式
        style.configure(
            "TLabelframe",
            background=background_color,
            foreground=text_color,
            font=("Segoe UI", 11, "bold")
        )
        
        style.configure(
            "TLabelframe.Label",
            background=background_color,
            foreground=primary_color,
            font=("Segoe UI", 11, "bold")
        )
        
        # 配置输入框样式
        style.configure(
            "TEntry",
            fieldbackground="white",
            foreground=text_color,
            font=("Segoe UI", 10)
        )
        
        # 配置下拉框样式
        style.configure(
            "TCombobox",
            fieldbackground="white",
            foreground=text_color,
            font=("Segoe UI", 10)
        )
        
        # 配置复选框和单选按钮样式
        style.configure(
            "TCheckbutton",
            background=background_color,
            foreground=text_color,
            font=("Segoe UI", 10)
        )
        
        style.configure(
            "TRadiobutton",
            background=background_color,
            foreground=text_color,
            font=("Segoe UI", 10)
        )
        
        # 配置列表框样式
        self.root.option_add("*Listbox.background", "white")
        self.root.option_add("*Listbox.foreground", text_color)
        self.root.option_add("*Listbox.font", ("Segoe UI", 10))
        self.root.option_add("*Listbox.selectBackground", secondary_color)
        self.root.option_add("*Listbox.selectForeground", "white")
    
    def create_file_selection_area(self):
        """创建文件选择区域"""
        file_frame = ttk.LabelFrame(self.main_frame, text="文件选择", padding="15")
        file_frame.pack(fill=tk.X, pady=10)
        
        # 文件选择按钮
        button_frame = ttk.Frame(file_frame)
        button_frame.pack(fill=tk.X, pady=8)
        
        # 创建按钮框架，使用grid布局更整齐
        btn_container = ttk.Frame(button_frame)
        btn_container.pack(side=tk.LEFT)
        
        ttk.Button(btn_container, text="选择文件", command=self.select_files, width=12).pack(side=tk.LEFT, padx=8)
        ttk.Button(btn_container, text="选择文件夹", command=self.select_folder, width=12).pack(side=tk.LEFT, padx=8)
        ttk.Button(btn_container, text="清空列表", command=self.clear_file_list, width=12).pack(side=tk.LEFT, padx=8)
        
        # 文件列表
        list_frame = ttk.Frame(file_frame)
        list_frame.pack(fill=tk.BOTH, expand=True, pady=8)
        
        # 列表框标题
        list_header = ttk.Frame(list_frame)
        list_header.pack(fill=tk.X, pady=4)
        ttk.Label(list_header, text="已选择的文档:", font=("Segoe UI", 10, "bold")).pack(side=tk.LEFT)
        
        # 滚动条
        scrollbar = ttk.Scrollbar(list_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 文件列表框 - 调整高度和边框效果
        self.file_listbox = tk.Listbox(
            list_frame, 
            yscrollcommand=scrollbar.set, 
            height=2,  # 进一步减少高度，只留2行
            borderwidth=1,
            relief="solid"
        )
        self.file_listbox.pack(fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.file_listbox.yview)
        
        # 添加列表框提示信息
        if not self.selected_files:
            self.file_listbox.insert(tk.END, "请点击上方按钮选择文档...")
            self.file_listbox.config(fg="#999999")
    
    def create_format_options_area(self):
        """创建格式化选项区域"""
        format_frame = ttk.LabelFrame(self.main_frame, text="格式化选项", padding="15")
        format_frame.pack(fill=tk.X, pady=10)
        
        # 配置文件选择
        profile_frame = ttk.Frame(format_frame)
        profile_frame.pack(fill=tk.X, pady=8)
        
        # 使用grid布局更整齐
        profile_frame.columnconfigure(0, weight=0)
        profile_frame.columnconfigure(1, weight=1)
        profile_frame.columnconfigure(2, weight=0)
        
        ttk.Label(profile_frame, text="配置文件:", font=("Segoe UI", 10, "bold")).grid(row=0, column=0, padx=8, pady=4, sticky=tk.W)
        
        self.profile_var = tk.StringVar(value="默认配置")
        profile_combo = ttk.Combobox(
            profile_frame, 
            textvariable=self.profile_var, 
            values=["默认配置", "学术文档", "自定义配置"],
            font=("Segoe UI", 10)
        )
        profile_combo.grid(row=0, column=1, padx=8, pady=4, sticky=tk.EW)
        
        # 高级选项按钮 - 增加样式
        ttk.Button(
            profile_frame, 
            text="高级选项", 
            command=self.open_format_options,
            width=10
        ).grid(row=0, column=2, padx=8, pady=4, sticky=tk.E)
    
    def create_numbering_options_area(self):
        """创建编号选项区域"""
        numbering_frame = ttk.LabelFrame(self.main_frame, text="章节编号选项", padding="15")
        numbering_frame.pack(fill=tk.X, pady=10)
        
        # 编号开关
        numbering_switch_frame = ttk.Frame(numbering_frame)
        numbering_switch_frame.pack(fill=tk.X, pady=8)
        
        # 使用grid布局更整齐
        numbering_switch_frame.columnconfigure(0, weight=0)
        numbering_switch_frame.columnconfigure(1, weight=1)
        numbering_switch_frame.columnconfigure(2, weight=0)
        numbering_switch_frame.columnconfigure(3, weight=1)
        
        # 创建自定义复选框
        def create_custom_checkbox(parent, text, variable, row, column):
            """创建自定义复选框，勾选时显示✅️"""
            # 复选框按钮
            def toggle_checkbox():
                new_value = not variable.get()
                variable.set(new_value)
                update_checkbox_display()
            
            # 更新复选框显示
            def update_checkbox_display():
                if variable.get():
                    checkbox_btn.config(text="✅️")
                else:
                    checkbox_btn.config(text="□")
            
            # 复选框按钮
            checkbox_btn = ttk.Button(
                parent, 
                text="✅️" if variable.get() else "□",
                command=toggle_checkbox,
                width=3,
                style="TButton"
            )
            checkbox_btn.grid(row=row, column=column, padx=5, pady=4, sticky=tk.W)
            
            # 文本标签
            ttk.Label(parent, text=text, font=("Segoe UI", 10)).grid(row=row, column=column+1, padx=5, pady=4, sticky=tk.W)
            
            # 初始更新
            update_checkbox_display()
        
        # 创建启用章节编号复选框
        self.enable_numbering_var = tk.BooleanVar(value=True)
        create_custom_checkbox(numbering_switch_frame, "启用章节编号", self.enable_numbering_var, 0, 0)
    
    def create_output_options_area(self):
        """创建输出选项区域"""
        output_frame = ttk.LabelFrame(self.main_frame, text="输出选项", padding="15")
        output_frame.pack(fill=tk.X, pady=10)
        
        # 输出方式 - 固定为覆盖原文件，禁用用户交互
        output_mode_frame = ttk.Frame(output_frame)
        output_mode_frame.pack(fill=tk.X, pady=8)
        
        ttk.Label(output_mode_frame, text="输出方式:", font=("Segoe UI", 10, "bold")).pack(side=tk.LEFT, padx=15, pady=4)
        
        # 固定输出方式为覆盖原文件
        self.output_mode_var = tk.StringVar(value="覆盖原文件")
        mode_container = ttk.Frame(output_mode_frame)
        mode_container.pack(side=tk.LEFT, padx=10)
        
        # 显示但禁用的单选按钮
        mode_label = ttk.Label(mode_container, text="覆盖原文件", font=("Segoe UI", 10))
        mode_label.pack(side=tk.LEFT, padx=15, pady=4)
        
        # 输出目录 - 固定为原始位置，禁用用户交互
        dir_frame = ttk.Frame(output_frame)
        dir_frame.pack(fill=tk.X, pady=8)
        
        # 使用grid布局
        dir_frame.columnconfigure(0, weight=0)
        dir_frame.columnconfigure(1, weight=1)
        
        ttk.Label(dir_frame, text="输出路径:", font=("Segoe UI", 10, "bold")).grid(row=0, column=0, padx=15, pady=4, sticky=tk.W)
        
        # 显示固定为原始位置的标签
        path_label = ttk.Label(dir_frame, text="文件原始位置", font=("Segoe UI", 10))
        path_label.grid(row=0, column=1, padx=8, pady=4, sticky=tk.W)
        
        # 重命名选项 - 固定为格式化V前缀及版本号，禁用用户交互
        rename_frame = ttk.Frame(output_frame)
        rename_frame.pack(fill=tk.X, pady=8)
        
        # 使用grid布局
        rename_frame.columnconfigure(0, weight=0)
        rename_frame.columnconfigure(1, weight=1)
        
        ttk.Label(rename_frame, text="重命名格式:", font=("Segoe UI", 10, "bold")).grid(row=0, column=0, padx=15, pady=4, sticky=tk.W)
        
        # 固定重命名格式为"格式化V"前缀及版本号
        self.rename_var = tk.StringVar(value="格式化V{version}_{original}")
        rename_label = ttk.Label(rename_frame, text="格式化V{version}_{original}", font=("Segoe UI", 10))
        rename_label.grid(row=0, column=1, padx=8, pady=4, sticky=tk.W)
    
    def create_action_buttons(self):
        """创建操作按钮区域"""
        action_frame = ttk.Frame(self.main_frame)
        action_frame.pack(fill=tk.X, pady=20)
        
        # 为开始按钮添加特殊样式
        style = ttk.Style()
        style.configure(
            "Accent.TButton",
            background="#4CAF50",
            foreground="white",
            font=("Segoe UI", 11, "bold"),
            padding=8
        )
        style.map(
            "Accent.TButton",
            background=[("active", "#45a049")],
            foreground=[("active", "white")]
        )
        
        # 创建按钮容器，使用grid布局更整齐
        btn_container = ttk.Frame(action_frame)
        btn_container.pack(side=tk.RIGHT)
        
        # 帮助按钮
        ttk.Button(
            btn_container, 
            text="帮助", 
            command=self.show_help,
            width=10
        ).pack(side=tk.RIGHT, padx=8)
        
        # 预览按钮
        ttk.Button(
            btn_container, 
            text="预览效果", 
            command=self.preview_effect,
            width=10
        ).pack(side=tk.RIGHT, padx=8)
        
        # 开始处理按钮 - 增加样式使其突出
        start_btn = ttk.Button(
            btn_container, 
            text="开始处理", 
            command=self.start_processing,
            width=14,
            style="Accent.TButton"
        )
        start_btn.pack(side=tk.RIGHT, padx=8)
        
        # 为开始处理按钮添加工具提示
        start_btn.bind('<Enter>', lambda e: self.show_tooltip(start_btn, "点击开始批量格式化文档"))
        start_btn.bind('<Leave>', lambda e: self.hide_tooltip())
    
    def select_files(self):
        """选择文件"""
        files = filedialog.askopenfilenames(
            title="选择Word文档",
            filetypes=[("Word文档", "*.docx *.doc"), ("所有文件", "*.*")]
        )
        
        if files:
            # 清除提示信息
            if self.file_listbox.size() == 1 and self.file_listbox.get(0) == "请点击上方按钮选择文档...":
                self.file_listbox.delete(0, tk.END)
                self.file_listbox.config(fg="#333333")
            
            for file in files:
                if file not in self.selected_files:
                    self.selected_files.append(file)
                    self.file_listbox.insert(tk.END, file)
    
    def select_folder(self):
        """选择文件夹"""
        folder = filedialog.askdirectory(title="选择文件夹")
        
        if folder:
            # 查找文件夹中的Word文档
            doc_files = []
            for root, _, files in os.walk(folder):
                for file in files:
                    if file.lower().endswith((".docx", ".doc")):
                        doc_files.append(os.path.join(root, file))
            
            if doc_files:
                # 清除提示信息
                if self.file_listbox.size() == 1 and self.file_listbox.get(0) == "请点击上方按钮选择文档...":
                    self.file_listbox.delete(0, tk.END)
                    self.file_listbox.config(fg="#333333")
                
                for file in doc_files:
                    if file not in self.selected_files:
                        self.selected_files.append(file)
                        self.file_listbox.insert(tk.END, file)
                messagebox.showinfo("提示", f"找到并添加了 {len(doc_files)} 个Word文档")
            else:
                messagebox.showinfo("提示", "所选文件夹中没有找到Word文档")
    
    def clear_file_list(self):
        """清空文件列表"""
        self.selected_files.clear()
        self.file_listbox.delete(0, tk.END)
        # 添加提示信息
        self.file_listbox.insert(tk.END, "请点击上方按钮选择文档...")
        self.file_listbox.config(fg="#999999")
    
    def select_output_dir(self):
        """选择输出目录"""
        dir = filedialog.askdirectory(title="选择输出目录")
        if dir:
            self.output_dir_var.set(dir)
    
    def open_format_options(self):
        """打开格式化选项窗口"""
        from src.core.format_engine import FormatProfile
        from src.ui.format_options_window import FormatOptionsWindow
        
        # 获取当前配置
        if self.profile_var.get() == "默认配置":
            current_profile = FormatProfile.get_default_profile()
        elif self.profile_var.get() == "学术文档":
            current_profile = FormatProfile.get_academic_profile()
        elif hasattr(self, 'custom_profile'):
            current_profile = self.custom_profile
        else:
            current_profile = FormatProfile.get_default_profile()
        
        # 打开配置窗口
        options_window = FormatOptionsWindow(self.root, current_profile)
        self.root.wait_window(options_window.window)
        
        # 获取配置结果
        result = options_window.get_result()
        if result:
            messagebox.showinfo("提示", "格式化配置已保存")
            # 保存配置供后续使用
            self.custom_profile = result
            self.profile_var.set("自定义配置")
    
    def start_processing(self):
        """开始处理"""
        if not self.selected_files:
            messagebox.showwarning("警告", "请先选择要处理的文档")
            return
        
        import datetime
        
        # 获取格式化配置
        from src.core.format_engine import FormatProfile
        if self.profile_var.get() == "默认配置":
            format_profile = FormatProfile.get_default_profile()
        elif self.profile_var.get() == "学术文档":
            format_profile = FormatProfile.get_academic_profile()
        elif hasattr(self, 'custom_profile'):
            format_profile = self.custom_profile
        else:
            format_profile = FormatProfile.get_default_profile()
        
        # 创建进度窗口
        from src.ui.progress_window import ProgressWindow
        progress_window = ProgressWindow(self.root, len(self.selected_files))
        
        # 创建批量处理器
        from src.core.batch_processor import BatchProcessor
        processor = BatchProcessor(self.selected_files)
        
        # 定义回调函数
        def progress_callback(current, total):
            progress_window.update_progress(current, total)
        
        def error_callback(file_path, error):
            progress_window.update_error(file_path, error)
        
        # 获取编号选项
        enable_numbering = self.enable_numbering_var.get()
        
        # 固定使用覆盖原文件模式，自动保存到原目录并添加前缀
        import threading
        def process_thread():
            processor.process_documents(format_profile, enable_numbering, False, progress_callback, error_callback)
            # 处理完成后显示信息
            summary = processor.get_summary()
            
            # 显示完成信息
            self.root.after(0, lambda: messagebox.showinfo("处理完成", f"处理已完成！\n\n" 
                                                          f"总文档数: {summary['total_documents']}\n" 
                                                          f"成功处理: {summary['processed_documents']}\n" 
                                                          f"处理失败: {summary['failed_documents']}\n\n" 
                                                          f"文件已保存到原目录，文件名格式：格式化V{datetime.datetime.now().strftime('%Y%m%d')}_原文件名"))
        
        thread = threading.Thread(target=process_thread)
        thread.daemon = True
        thread.start()
    
    def preview_effect(self):
        """预览效果"""
        if not self.selected_files:
            messagebox.showwarning("警告", "请先选择要处理的文档")
            return
        
        # 这里将在后续任务中实现预览功能
        messagebox.showinfo("提示", "预览功能将在后续版本中实现")
    
    def show_help(self):
        """显示帮助信息"""
        help_text = """Word格式化工具使用说明：

1. 文件选择：
   - 点击"选择文件"按钮选择单个或多个Word文档
   - 点击"选择文件夹"按钮批量选择文件夹中的Word文档
   - 点击"清空列表"按钮清空已选择的文件列表

2. 格式化选项：
   - 选择预设的配置文件（默认配置、学术文档）
   - 点击"高级选项"按钮自定义格式化规则

3. 输出选项：
   - 选择"覆盖原文件"或"指定输出目录"
   - 选择输出目录
   - 设置重命名模式（支持 {original} 和 {timestamp} 占位符）

4. 操作：
   - 点击"开始处理"按钮批量格式化文档
   - 点击"预览效果"按钮预览格式化效果
   - 点击"帮助"按钮查看使用说明

注意：处理大量文档可能需要较长时间，请耐心等待。"""
        messagebox.showinfo("帮助", help_text)
    
    def show_tooltip(self, widget, text):
        """显示工具提示"""
        self.tooltip = tk.Toplevel(widget)
        self.tooltip.wm_overrideredirect(True)
        self.tooltip.wm_geometry(f"+{widget.winfo_rootx() + 10}+{widget.winfo_rooty() - 30}")
        label = ttk.Label(self.tooltip, text=text, background="#ffffe0", relief="solid", borderwidth=1, padding=5)
        label.pack()
    
    def hide_tooltip(self):
        """隐藏工具提示"""
        if hasattr(self, 'tooltip'):
            self.tooltip.destroy()
            delattr(self, 'tooltip')