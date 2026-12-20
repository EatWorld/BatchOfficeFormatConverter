import os
import shutil
import win32com.client
import pythoncom
import win32file
import win32con
import pywintypes
import time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from threading import Event, Thread
import queue
from datetime import datetime

from office_safety import (
    APP_VERSION,
    ConversionConfig,
    DEFAULT_ARCHIVE_DIR_NAME,
    cleanup_staging_dir,
    create_isolated_office_app,
    create_staging_dir,
    handle_original_file,
    publish_without_overwrite,
    safe_quit_office_app,
    scan_convertible_files,
    set_file_times_safe,
    validate_archive_dir,
    validate_ooxml_file,
)

# 现代化主题配色
COLORS = {
    'primary': '#2563eb',      # 蓝色主色调
    'primary_dark': '#1d4ed8', # 深蓝色
    'secondary': '#10b981',    # 绿色
    'danger': '#ef4444',       # 红色
    'warning': '#f59e0b',      # 橙色
    'info': '#3b82f6',         # 信息蓝色
    'background': '#f8fafc',   # 浅灰背景
    'surface': '#ffffff',      # 白色表面
    'text': '#1f2937',         # 深灰文字
    'text_light': '#6b7280',   # 浅灰文字
    'border': '#e5e7eb',       # 边框颜色
    'hover': '#f3f4f6'         # 悬停颜色
}

class OfficeConverterGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Office格式批量转换工具 - 现代版")
        self.root.geometry("1200x800")
        self.root.minsize(1100, 750)
        
        # 设置现代化样式
        self.setup_styles()
        
        # 设置窗口图标（如果有的话）
        try:
            self.root.iconbitmap(default="office.ico")
        except:
            pass
        
        # 创建变量
        self.source_dir = tk.StringVar()
        self.convert_doc = tk.BooleanVar(value=True)
        self.convert_xls = tk.BooleanVar(value=True)
        self.preserve_timestamps = tk.BooleanVar(value=True)
        self.archive_originals = tk.BooleanVar(value=False)
        self.custom_archive_dir = tk.StringVar()
        self.use_custom_archive = tk.BooleanVar(value=False)
        self.overwrite_original = tk.BooleanVar(value=False)
        self.export_markdown = tk.BooleanVar(value=False)
        self.language = tk.StringVar(value="中文")
        
        # 初始化队列
        self.log_queue = queue.Queue()
        self.progress_queue = queue.Queue()
        self.stats_queue = queue.Queue()
        self.ui_queue = queue.Queue()

        # 转换状态
        self.cancel_event = Event()
        self.conversion_thread = None
        self.active_config = None
        self._disabled_widgets_backup = []
        self._current_language = "中文"
        self._closing = False
        self.is_converting = False
        self.total_files = 0
        self.converted_files = 0
        self.skipped_files = 0
        self.error_files = 0
        self.archive_error_files = 0
        self.conflict_files = 0
        
        self.create_menu()
        self.create_widgets()
        self.setup_layout()
        
        # 定时任务 ID 记录（退出前取消，防止 invalid command name 提示）
        self._log_after_id = None
        self._init_stats_after_id = None
        self._close_poll_after_id = None

        # 启动日志更新定时器
        self._log_after_id = self.root.after(100, self.update_log)

        # 初始化底部统计显示（在create_widgets之后）
        self._init_stats_after_id = self.root.after(200, self.init_stats_display)
        
    def create_menu(self):
        """创建菜单栏"""
        self.menubar = tk.Menu(self.root)
        self.root.config(menu=self.menubar)
        
        # 帮助菜单（左侧）
        self.help_menu = tk.Menu(self.menubar, tearoff=0)
        self.menubar.add_cascade(label="帮助", menu=self.help_menu)
        self.help_menu.add_command(label="使用帮助", command=self.show_help_wrapper)
        self.help_menu.add_separator()
        self.help_menu.add_command(label="关于", command=self.show_about_wrapper)
        
        # 语言菜单（右侧）
        self.language_menu = tk.Menu(self.menubar, tearoff=0)
        self.menubar.add_cascade(label="Language", menu=self.language_menu)
        self.language_menu_index = 1
        self.language_menu.add_radiobutton(label="中文", variable=self.language, value="中文", command=self.change_language)
        self.language_menu.add_radiobutton(label="English", variable=self.language, value="English", command=self.change_language)
        
    def show_help(self):
        """显示帮助信息"""
        help_text = """📖 Office格式批量转换工具使用帮助

🔧 基本操作：
1. 点击"浏览"按钮选择包含Office文件的目录
2. 选择需要转换的文件类型（DOC→DOCX、XLS→XLSX）
3. 根据需要选择其他选项：
   • 备份到默认文件夹：转换后将原文件移动到源目录下的"旧格式文件"文件夹
   • 备份到自定义文件夹：转换后将原文件移动到您指定的文件夹
   • 转换后直接覆盖原文件：转换完成后删除原文件，只保留新格式文件
   • 保留原始时间戳：新文件保持与原文件相同的时间信息
4. 点击"开始转换"按钮启动转换过程
5. 可随时点击"停止转换"按钮中止操作

📊 进度监控：
• 底部面板实时显示转换进度和统计信息
• 右侧日志区域显示详细的转换过程
• 转换完成后会弹出统计报告

⚠️ 注意事项：
• 程序会自动跳过受密码保护的文件
• 转换过程中请勿关闭Microsoft Office应用程序
• 建议在转换前备份重要文件
• 程序支持递归处理子目录中的文件"""
        
        self.show_text_dialog("使用帮助", help_text)
        
    def show_about(self):
         """显示关于信息"""
         about_text = """📄 Office格式批量转换工具

版本：2.3.1
 作者：张鑫鑫
 单位：蚌埠市蚌山区燕山乡人民政府
 
 功能特点：
 • 批量转换DOC到DOCX格式
 • 批量转换XLS到XLSX格式
 • 保留原始文件时间戳
 • 自动备份原始文件
 • 现代化图形界面
 • 实时进度监控
 
 技术支持：
 基于Python + tkinter开发
 使用Microsoft Office COM组件进行文件转换
 
 项目地址：
 https://github.com/EatWorld/BatchOfficeFormatConverter
 
 © 2024 蚌埠市蚌山区燕山乡人民政府"""
         
         self.show_text_dialog("关于", about_text)
    
    def show_help_english(self):
        """显示英文帮助信息"""
        help_text = """📖 Office Format Batch Converter Help

🔧 Basic Operations:
1. Click "Browse" button to select directory containing Office files
2. Choose file types to convert (DOC→DOCX, XLS→XLSX)
3. Select additional options as needed:
   • Backup to Default Folder: Move original files to "Old Format Files" folder in source directory
   • Backup to Custom Folder: Move original files to your specified folder
   • Overwrite Original Files Directly: Delete original files after conversion, keeping only new format files
   • Preserve Original Timestamps: Keep same time information as original files
4. Click "Start Conversion" button to begin conversion process
5. Click "Stop Conversion" button to abort operation at any time

📊 Progress Monitoring:
• Bottom panel shows real-time conversion progress and statistics
• Right log area displays detailed conversion process
• Statistical report will pop up after conversion completes

⚠️ Important Notes:
• Program automatically skips password-protected files
• Do not close Microsoft Office applications during conversion
• Recommend backing up important files before conversion
• Program supports recursive processing of files in subdirectories"""
        
        self.show_text_dialog("Help", help_text)
        
    def show_about_english(self):
        """显示英文关于信息"""
        about_text = """📄 Office Format Batch Converter

Version: 2.3.1
Author: Zhang Xinxin
Organization: Yanshan Township People's Government, Bengshan District, Bengbu City

Features:
• Batch convert DOC to DOCX format
• Batch convert XLS to XLSX format
• Preserve original file timestamps
• Automatic archiving of original files
• Modern graphical interface
• Real-time progress monitoring

Technical Support:
Developed with Python + tkinter
Uses Microsoft Office COM components for file conversion

Project Repository:
https://github.com/EatWorld/BatchOfficeFormatConverter

© 2024 Yanshan Township People's Government, Bengshan District, Bengbu City"""
        
        self.show_text_dialog("About", about_text)
    
    def show_help_wrapper(self):
        """帮助功能包装器"""
        if self.language.get() == "English":
            self.show_help_english()
        else:
            self.show_help()
    
    def show_about_wrapper(self):
        """关于功能包装器"""
        if self.language.get() == "English":
            self.show_about_english()
        else:
            self.show_about()
    
    def change_language(self):
        """切换语言（转换运行中或停止清理中禁止切换）"""
        if self.is_task_running():
            # 回滚语言变量，绝不重建控件或破坏正在运行的任务状态
            self.language.set(self._current_language)
            self.log_message("⚠️ 转换正在进行中，已阻止切换语言，请等待任务结束后重试。")
            return
        selected_lang = self.language.get()
        if selected_lang == "English":
            self.update_interface_language("English")
        else:
            self.update_interface_language("中文")

    def update_interface_language(self, lang):
        """更新界面语言（含独立防重入保护）"""
        if self.is_task_running():
            self.language.set(self._current_language)
            self.log_message("⚠️ 转换正在进行中，已阻止切换语言。")
            return
        if lang == "English":
            # 更新窗口标题
            self.root.title("Office File Batch Converter")
            
            # 重新创建界面
            self.recreate_interface_english()
            self._current_language = "English"
            self.language.set("English")
            
            # 更新菜单标签
            try:
                menubar = self.root.nametowidget(self.root['menu'])
                menubar.entryconfig(0, label="Help")
                menubar.entryconfig(1, label="Language")
            except Exception:
                pass
        else:
            # 更新窗口标题
            self.root.title("Office文档批量转换工具")
            
            # 重新创建界面
            self.recreate_interface_chinese()
            self._current_language = "中文"
            self.language.set("中文")
            
            # 更新菜单标签
            try:
                menubar = self.root.nametowidget(self.root['menu'])
                menubar.entryconfig(0, label="帮助")
                menubar.entryconfig(1, label="Language")
            except Exception:
                pass
    
    def recreate_interface_english(self):
        """重新创建英文界面"""
        # 清除现有内容
        for widget in self.left_frame.winfo_children():
            widget.destroy()
        for widget in self.right_frame.winfo_children():
            widget.destroy()
        for widget in self.bottom_frame.winfo_children():
            widget.destroy()
        
        # 更新窗口标题
        self.root.title("Office File Batch Converter")
        
        # 更新菜单标签
        try:
            menubar = self.root.nametowidget(self.root['menu'])
            menubar.entryconfig("帮助", label="Help")
            
            # 更新帮助菜单项
            self.help_menu.entryconfig("使用帮助", label="User Guide")
            self.help_menu.entryconfig("关于", label="About")
        except:
            pass
        
        # 重新创建英文界面
        self.create_left_panel_english()
        self.create_right_panel_english()
        self.create_bottom_panel_english()
    
    def recreate_interface_chinese(self):
        """重新创建中文界面"""
        # 清除现有内容
        for widget in self.left_frame.winfo_children():
            widget.destroy()
        for widget in self.right_frame.winfo_children():
            widget.destroy()
        for widget in self.bottom_frame.winfo_children():
            widget.destroy()
        
        # 更新窗口标题
        self.root.title("Office文档批量转换工具")
        
        # 更新菜单标签
        try:
            menubar = self.root.nametowidget(self.root['menu'])
            menubar.entryconfig("Help", label="帮助")
            
            # 更新帮助菜单项
            self.help_menu.entryconfig("User Guide", label="使用帮助")
            self.help_menu.entryconfig("About", label="关于")
        except:
            pass
        
        # 重新创建中文界面
        self.create_left_panel()
        self.create_right_panel()
        self.create_bottom_panel()
         
    def show_text_dialog(self, title, text):
        """显示可选择文本的对话框"""
        dialog = tk.Toplevel(self.root)
        dialog.title(title)
        dialog.geometry("600x500")
        dialog.configure(bg=COLORS['background'])
        dialog.resizable(True, True)
        
        # 设置对话框居中
        dialog.transient(self.root)
        dialog.grab_set()
        
        # 创建主框架
        main_frame = tk.Frame(dialog, bg=COLORS['background'])
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        # 创建文本框和滚动条
        text_frame = tk.Frame(main_frame, bg=COLORS['background'])
        text_frame.pack(fill=tk.BOTH, expand=True)
        
        # 文本控件
        text_widget = tk.Text(
            text_frame,
            wrap=tk.WORD,
            font=("Microsoft YaHei", 10),
            bg=COLORS['surface'],
            fg=COLORS['text'],
            relief='solid',
            bd=1,
            padx=15,
            pady=15,
            selectbackground=COLORS['primary'],
            selectforeground='white',
            state=tk.DISABLED,
            cursor="arrow"
        )
        
        # 滚动条
        scrollbar = tk.Scrollbar(text_frame, orient=tk.VERTICAL, command=text_widget.yview)
        text_widget.configure(yscrollcommand=scrollbar.set)
        
        # 布局
        text_widget.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 插入文本
        text_widget.config(state=tk.NORMAL)
        text_widget.insert(tk.END, text)
        text_widget.config(state=tk.DISABLED)  # 设置为只读但可选择
        
        # 按钮框架
        button_frame = tk.Frame(main_frame, bg=COLORS['background'])
        button_frame.pack(fill=tk.X, pady=(15, 0))
        
        # 复制按钮
        copy_button = tk.Button(
            button_frame,
            text="📋 复制全部",
            font=("Microsoft YaHei", 9),
            bg=COLORS['primary'],
            fg='white',
            relief='flat',
            padx=20,
            pady=8,
            cursor='hand2',
            command=lambda: self.copy_text_to_clipboard(text_widget)
        )
        copy_button.pack(side=tk.LEFT)
        
        # 关闭按钮
        close_button = tk.Button(
            button_frame,
            text="关闭",
            font=("Microsoft YaHei", 9),
            bg=COLORS['secondary'],
            fg=COLORS['text'],
            relief='flat',
            padx=20,
            pady=8,
            cursor='hand2',
            command=dialog.destroy
        )
        close_button.pack(side=tk.RIGHT)
        
        # 居中显示对话框
        dialog.update_idletasks()
        x = (dialog.winfo_screenwidth() // 2) - (dialog.winfo_width() // 2)
        y = (dialog.winfo_screenheight() // 2) - (dialog.winfo_height() // 2)
        dialog.geometry(f"+{x}+{y}")
        
        # 设置焦点
        text_widget.focus_set()
        
    def copy_text_to_clipboard(self, text_widget):
        """复制文本到剪贴板"""
        try:
            # 获取所有文本
            text = text_widget.get(1.0, tk.END).strip()
            # 复制到剪贴板
            self.root.clipboard_clear()
            self.root.clipboard_append(text)
            # 显示提示
            messagebox.showinfo("复制成功", "文本已复制到剪贴板")
        except Exception as e:
            messagebox.showerror("复制失败", f"复制文本时出错：{str(e)}")
            
    def on_custom_archive_change(self, *args):
        """处理自定义归档选项变化"""
        if self.use_custom_archive.get():
            # 启用自定义文件夹选择
            self.custom_dir_entry.config(state='normal')
            self.custom_dir_button.config(state='normal', bg=COLORS['secondary'])
            # 禁用其他选项
            self.archive_originals.set(False)
            self.overwrite_original.set(False)
        else:
            # 禁用自定义文件夹选择
            self.custom_dir_entry.config(state='disabled')
            self.custom_dir_button.config(state='disabled', bg=COLORS['border'])
            
    def on_default_archive_change(self, *args):
        """处理默认归档选项变化"""
        if self.archive_originals.get():
            # 禁用其他选项
            self.use_custom_archive.set(False)
            self.overwrite_original.set(False)
            
    def on_overwrite_change(self, *args):
        """处理覆盖原文件选项变化"""
        if self.overwrite_original.get():
            # 禁用其他选项
            self.archive_originals.set(False)
            self.use_custom_archive.set(False)
            
    def select_custom_archive_dir(self):
        """选择自定义备份文件夹"""
        directory = filedialog.askdirectory(
            title="选择备份文件夹",
            initialdir=self.source_dir.get() if self.source_dir.get() else os.getcwd()
        )
        if directory:
            self.custom_archive_dir.set(directory)
        
    def init_stats_display(self):
        """初始化统计显示"""
        initial_stats = "📈 可转换文件: 0 | ✅ 已转换: 0 | ⏭️ 跳过: 0 | ❌ 错误: 0"
        self.stats_queue.put(initial_stats)
        
    def setup_styles(self):
        """设置现代化样式主题"""
        style = ttk.Style()
        
        # 配置主题
        style.theme_use('clam')
        
        # 自定义样式
        style.configure('Title.TLabel', 
                       font=('Segoe UI', 16, 'bold'),
                       foreground=COLORS['text'])
        
        style.configure('Heading.TLabel',
                       font=('Segoe UI', 12, 'bold'),
                       foreground=COLORS['text'])
        
        style.configure('Modern.TButton',
                       font=('Segoe UI', 10),
                       padding=(20, 10))
        
        style.configure('Primary.TButton',
                       font=('Segoe UI', 10, 'bold'),
                       padding=(20, 12))
        
        style.configure('Success.TButton',
                       font=('Segoe UI', 10),
                       padding=(15, 8))
        
        style.configure('Modern.TCheckbutton',
                       font=('Segoe UI', 10),
                       foreground=COLORS['text'])
        
        style.configure('Stats.TLabel',
                       font=('Segoe UI', 9),
                       foreground=COLORS['text_light'])
        
        # 设置根窗口背景
        self.root.configure(bg=COLORS['background'])
        
    def create_widgets(self):
        """创建界面组件"""
        # 设置窗口样式 - 1200x800像素（增加高度以容纳更多选项）
        self.root.title("Office格式批量转换工具")
        self.root.geometry("1200x800")
        self.root.configure(bg=COLORS['background'])
        self.root.resizable(True, True)  # 允许调整窗口大小
        
        # 创建标题区域
        title_frame = tk.Frame(self.root, bg=COLORS['background'], height=50)
        title_frame.pack(fill=tk.X, pady=(8, 0))
        title_frame.pack_propagate(False)
        
        title_label = tk.Label(
            title_frame,
            text="📄 Office 文档批量转换工具",
            font=("Microsoft YaHei", 16, "bold"),
            fg=COLORS['primary'],
            bg=COLORS['background']
        )
        title_label.pack(expand=True)
        
        # 创建主内容区域（调整高度：800-50标题-150底部进度=600像素）
        main_frame = tk.Frame(self.root, bg=COLORS['background'], height=600)
        main_frame.pack(fill=tk.X, padx=10, pady=(8, 0))
        main_frame.pack_propagate(False)
        
        # 左侧控制面板 - 590像素宽（增加宽度）
        self.left_frame = tk.Frame(main_frame, bg=COLORS['surface'], width=590, relief='solid', bd=1)
        self.left_frame.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 5))
        self.left_frame.pack_propagate(False)
        
        # 右侧日志面板 - 590像素宽（增加宽度）
        self.right_frame = tk.Frame(main_frame, bg=COLORS['surface'], width=590, relief='solid', bd=1)
        self.right_frame.pack(side=tk.RIGHT, fill=tk.Y, padx=(5, 0))
        self.right_frame.pack_propagate(False)
        
        # 底部进度面板 - 增加高度到150像素，确保统计信息可见
        self.bottom_frame = tk.Frame(self.root, bg=COLORS['surface'], height=150, relief='solid', bd=1)
        self.bottom_frame.pack(fill=tk.X, padx=10, pady=(8, 8))
        self.bottom_frame.pack_propagate(False)
        
        # 创建各个区域内容
        self.create_left_panel()
        self.create_right_panel()
        self.create_bottom_panel()
        
    def create_left_panel(self):
        # 左侧面板内容区域
        content_frame = tk.Frame(self.left_frame, bg=COLORS['surface'])
        content_frame.pack(fill="both", expand=True, padx=15, pady=15)
        
        # 目录选择区域
        dir_label = tk.Label(
            content_frame,
            text="📁 选择转换目录",
            font=("Microsoft YaHei", 12, "bold"),
            fg=COLORS['text'],
            bg=COLORS['surface']
        )
        dir_label.pack(anchor="w", pady=(0, 5))
        
        dir_frame = tk.Frame(content_frame, bg=COLORS['surface'])
        dir_frame.pack(fill="x", pady=(0, 15))
        
        self.directory_entry = tk.Entry(
            dir_frame,
            textvariable=self.source_dir,
            font=("Microsoft YaHei", 10),
            bg=COLORS['background'],
            fg=COLORS['text'],
            relief="flat",
            bd=1
        )
        self.directory_entry.pack(side="left", fill="x", expand=True, ipady=8)
        
        browse_btn = tk.Button(
            dir_frame,
            text="浏览",
            command=self.browse_directory,
            font=("Microsoft YaHei", 10),
            bg=COLORS['primary'],
            fg="white",
            relief="flat",
            padx=20
        )
        browse_btn.pack(side="right", padx=(10, 0))
        
        # 转换选项区域
        options_label = tk.Label(
            content_frame,
            text="⚙️ 转换选项",
            font=("Microsoft YaHei", 12, "bold"),
            fg=COLORS['text'],
            bg=COLORS['surface']
        )
        options_label.pack(anchor="w", pady=(15, 5))
        
        options_frame = tk.Frame(content_frame, bg=COLORS['surface'])
        options_frame.pack(fill="x", pady=(0, 15))
        
        # 转换类型选项（横向排列）
        convert_frame = tk.Frame(options_frame, bg=COLORS['surface'])
        convert_frame.pack(fill="x", pady=(0, 10))
        
        # 第一行：转换选项
        convert_row1 = tk.Frame(convert_frame, bg=COLORS['surface'])
        convert_row1.pack(fill="x", pady=2)
        
        doc_cb = self.create_modern_checkbox(convert_row1, "转换 DOC → DOCX", self.convert_doc)
        doc_cb.pack(side="left", padx=(0, 20))
        
        xls_cb = self.create_modern_checkbox(convert_row1, "转换 XLS → XLSX", self.convert_xls)
        xls_cb.pack(side="left")
        
        # 第二行：时间戳选项（与第一行对齐）
        convert_row2 = tk.Frame(convert_frame, bg=COLORS['surface'])
        convert_row2.pack(fill="x", pady=2)
        
        timestamp_cb = self.create_modern_checkbox(convert_row2, "保留原始时间戳", self.preserve_timestamps)
        timestamp_cb.pack(side="left", padx=(0, 20))

        md_cb = self.create_modern_checkbox(convert_row2, "同时导出 Markdown（可选）", self.export_markdown)
        md_cb.pack(side="left", padx=(0, 15))

        lo_btn = tk.Button(
            convert_row2,
            text="🔧 检测/安装 LibreOffice",
            command=self.check_or_install_libreoffice,
            font=("Microsoft YaHei", 9),
            bg=COLORS['info'],
            fg="white",
            relief="flat",
            padx=10,
            cursor='hand2'
        )
        lo_btn.pack(side="left")
        
        # 分隔线
        separator = tk.Frame(options_frame, height=1, bg=COLORS['border'])
        separator.pack(fill="x", pady=(5, 10))
        
        # 归档选项标题
        archive_label = tk.Label(
            options_frame,
            text="📁 原文件处理",
            font=("Microsoft YaHei", 12, "bold"),
            fg=COLORS['text'],
            bg=COLORS['surface']
        )
        archive_label.pack(anchor="w", pady=(0, 5))
        
        # 归档选项框架（横向排列）
        archive_frame = tk.Frame(options_frame, bg=COLORS['surface'])
        archive_frame.pack(fill="x", pady=(0, 10))
        
        # 第一行：备份和覆盖选项
        archive_row1 = tk.Frame(archive_frame, bg=COLORS['surface'])
        archive_row1.pack(fill="x", pady=2)
        
        archive_cb = self.create_modern_checkbox(archive_row1, "备份到默认文件夹", self.archive_originals)
        archive_cb.pack(side="left", padx=(0, 20))
        
        overwrite_cb = self.create_modern_checkbox(archive_row1, "转换后直接覆盖原文件", self.overwrite_original)
        overwrite_cb.pack(side="left")
        
        # 第二行：自定义备份选项
        archive_row2 = tk.Frame(archive_frame, bg=COLORS['surface'])
        archive_row2.pack(fill="x", pady=2)
        
        custom_archive_cb = self.create_modern_checkbox(archive_row2, "备份到自定义文件夹", self.use_custom_archive)
        custom_archive_cb.pack(side="left", padx=(0, 0))
        
        # 自定义文件夹选择框架
        custom_dir_frame = tk.Frame(archive_frame, bg=COLORS['surface'])
        custom_dir_frame.pack(fill="x", pady=(5, 0), padx=(20, 0))
        
        self.custom_dir_entry = tk.Entry(
            custom_dir_frame,
            textvariable=self.custom_archive_dir,
            font=("Microsoft YaHei", 9),
            bg=COLORS['background'],
            fg=COLORS['text'],
            relief='solid',
            bd=1,
            state='disabled'
        )
        self.custom_dir_entry.pack(side="left", fill="x", expand=True, padx=(0, 5))
        
        self.custom_dir_button = tk.Button(
            custom_dir_frame,
            text="📁 选择",
            command=self.select_custom_archive_dir,
            font=("Microsoft YaHei", 9),
            bg=COLORS['border'],
            fg=COLORS['text'],
            relief='solid',
            bd=1,
            state='disabled',
            cursor='hand2'
        )
        self.custom_dir_button.pack(side="right")
        
        # 绑定归档选项变化事件
        self.use_custom_archive.trace('w', self.on_custom_archive_change)
        self.archive_originals.trace('w', self.on_default_archive_change)
        self.overwrite_original.trace('w', self.on_overwrite_change)
        

        
        # 控制面板
        control_label = tk.Label(
            content_frame,
            text="🎮 控制面板",
            font=("Microsoft YaHei", 12, "bold"),
            fg=COLORS['text'],
            bg=COLORS['surface']
        )
        control_label.pack(anchor="w", pady=(15, 5))
        
        control_frame = tk.Frame(content_frame, bg=COLORS['surface'])
        control_frame.pack(fill="x", pady=(0, 20))
        
        self.start_button = tk.Button(
            control_frame,
            text="🚀 开始转换",
            command=self.start_conversion,
            font=("Microsoft YaHei", 10),
            bg=COLORS['secondary'],
            fg="white",
            relief="flat",
            width=12,
            height=2
        )
        self.start_button.pack(side="left", padx=(0, 10))
        
        self.stop_button = tk.Button(
            control_frame,
            text="⏹️ 停止转换",
            command=self.stop_conversion,
            font=("Microsoft YaHei", 10),
            bg=COLORS['border'],
            fg=COLORS['text'],
            relief="flat",
            width=12,
            height=2,
            state="disabled"
        )
        self.stop_button.pack(side="left")
    
    def create_left_panel_english(self):
        # Left panel content area
        content_frame = tk.Frame(self.left_frame, bg=COLORS['surface'])
        content_frame.pack(fill="both", expand=True, padx=15, pady=15)
        
        # Directory selection area
        dir_label = tk.Label(
            content_frame,
            text="📁 Select Conversion Directory",
            font=("Microsoft YaHei", 12, "bold"),
            fg=COLORS['text'],
            bg=COLORS['surface']
        )
        dir_label.pack(anchor="w", pady=(0, 5))
        
        dir_frame = tk.Frame(content_frame, bg=COLORS['surface'])
        dir_frame.pack(fill="x", pady=(0, 15))
        
        self.directory_entry = tk.Entry(
            dir_frame,
            textvariable=self.source_dir,
            font=("Microsoft YaHei", 10),
            bg=COLORS['background'],
            fg=COLORS['text'],
            relief="flat",
            bd=1
        )
        self.directory_entry.pack(side="left", fill="x", expand=True, ipady=8)
        
        browse_btn = tk.Button(
            dir_frame,
            text="Browse",
            command=self.browse_directory,
            font=("Microsoft YaHei", 10),
            bg=COLORS['primary'],
            fg="white",
            relief="flat",
            padx=20
        )
        browse_btn.pack(side="right", padx=(10, 0))
        
        # Conversion options area
        options_label = tk.Label(
            content_frame,
            text="⚙️ Conversion Options",
            font=("Microsoft YaHei", 12, "bold"),
            fg=COLORS['text'],
            bg=COLORS['surface']
        )
        options_label.pack(anchor="w", pady=(15, 5))
        
        options_frame = tk.Frame(content_frame, bg=COLORS['surface'])
        options_frame.pack(fill="x", pady=(0, 15))
        
        # Conversion type options (horizontal layout)
        convert_frame = tk.Frame(options_frame, bg=COLORS['surface'])
        convert_frame.pack(fill="x", pady=(0, 10))
        
        # First row: conversion options
        convert_row1 = tk.Frame(convert_frame, bg=COLORS['surface'])
        convert_row1.pack(fill="x", pady=2)
        
        doc_cb = self.create_modern_checkbox(convert_row1, "Convert DOC → DOCX", self.convert_doc)
        doc_cb.pack(side="left", padx=(0, 20))
        
        xls_cb = self.create_modern_checkbox(convert_row1, "Convert XLS → XLSX", self.convert_xls)
        xls_cb.pack(side="left")
        
        # Second row: timestamp option (aligned with first row)
        convert_row2 = tk.Frame(convert_frame, bg=COLORS['surface'])
        convert_row2.pack(fill="x", pady=2)
        
        timestamp_cb = self.create_modern_checkbox(convert_row2, "Preserve Original Timestamps", self.preserve_timestamps)
        timestamp_cb.pack(side="left", padx=(0, 20))

        md_cb = self.create_modern_checkbox(convert_row2, "Also Export Markdown (Optional)", self.export_markdown)
        md_cb.pack(side="left", padx=(0, 15))

        lo_btn = tk.Button(
            convert_row2,
            text="🔧 Check/Install LibreOffice",
            command=self.check_or_install_libreoffice,
            font=("Microsoft YaHei", 9),
            bg=COLORS['info'],
            fg="white",
            relief="flat",
            padx=10,
            cursor='hand2'
        )
        lo_btn.pack(side="left")
        
        # Separator
        separator = tk.Frame(options_frame, height=1, bg=COLORS['border'])
        separator.pack(fill="x", pady=(5, 10))
        
        # Archive options title
        archive_label = tk.Label(
            options_frame,
            text="📁 Original File Handling",
            font=("Microsoft YaHei", 10, "bold"),
            fg=COLORS['text'],
            bg=COLORS['surface']
        )
        archive_label.pack(anchor="w", pady=(0, 5))
        
        # Archive options frame (horizontal layout)
        archive_frame = tk.Frame(options_frame, bg=COLORS['surface'])
        archive_frame.pack(fill="x", pady=(0, 10))
        
        # First row: backup and overwrite options
        archive_row1 = tk.Frame(archive_frame, bg=COLORS['surface'])
        archive_row1.pack(fill="x", pady=2)
        
        archive_cb = self.create_modern_checkbox(archive_row1, "Backup to Default Folder", self.archive_originals)
        archive_cb.pack(side="left", padx=(0, 20))
        
        overwrite_cb = self.create_modern_checkbox(archive_row1, "Overwrite Original Files Directly", self.overwrite_original)
        overwrite_cb.pack(side="left")
        
        # Second row: custom backup option
        archive_row2 = tk.Frame(archive_frame, bg=COLORS['surface'])
        archive_row2.pack(fill="x", pady=2)
        
        custom_archive_cb = self.create_modern_checkbox(archive_row2, "Backup to Custom Folder", self.use_custom_archive)
        custom_archive_cb.pack(side="left", padx=(0, 0))
        
        # Custom folder selection frame
        custom_dir_frame = tk.Frame(archive_frame, bg=COLORS['surface'])
        custom_dir_frame.pack(fill="x", pady=(5, 0), padx=(20, 0))
        
        self.custom_dir_entry = tk.Entry(
            custom_dir_frame,
            textvariable=self.custom_archive_dir,
            font=("Microsoft YaHei", 9),
            bg=COLORS['background'],
            fg=COLORS['text'],
            relief='solid',
            bd=1,
            state='disabled'
        )
        self.custom_dir_entry.pack(side="left", fill="x", expand=True, padx=(0, 5))
        
        self.custom_dir_button = tk.Button(
            custom_dir_frame,
            text="📁 Select",
            command=self.select_custom_archive_dir,
            font=("Microsoft YaHei", 9),
            bg=COLORS['border'],
            fg=COLORS['text'],
            relief='solid',
            bd=1,
            state='disabled',
            cursor='hand2'
        )
        self.custom_dir_button.pack(side="right")
        
        # Bind archive option change events
        self.use_custom_archive.trace('w', self.on_custom_archive_change)
        self.archive_originals.trace('w', self.on_default_archive_change)
        self.overwrite_original.trace('w', self.on_overwrite_change)
        
        # Control panel
        control_label = tk.Label(
            content_frame,
            text="🎮 Control Panel",
            font=("Microsoft YaHei", 12, "bold"),
            fg=COLORS['text'],
            bg=COLORS['surface']
        )
        control_label.pack(anchor="w", pady=(15, 5))
        
        control_frame = tk.Frame(content_frame, bg=COLORS['surface'])
        control_frame.pack(fill="x", pady=(0, 20))
        
        self.start_button = tk.Button(
            control_frame,
            text="🚀 Start Conversion",
            command=self.start_conversion,
            font=("Microsoft YaHei", 10),
            bg=COLORS['secondary'],
            fg="white",
            relief="flat",
            width=15,
            height=2
        )
        self.start_button.pack(side="left", padx=(0, 10))
        
        self.stop_button = tk.Button(
            control_frame,
            text="⏹️ Stop Conversion",
            command=self.stop_conversion,
            font=("Microsoft YaHei", 10),
            bg=COLORS['border'],
            fg=COLORS['text'],
            relief="flat",
            width=15,
            height=2,
            state="disabled"
        )
        self.stop_button.pack(side="left")
    
    def create_right_panel_english(self):
        # Right panel content area
        content_frame = tk.Frame(self.right_frame, bg=COLORS['surface'])
        content_frame.pack(fill="both", expand=True, padx=15, pady=15)
        
        # Log title
        log_label = tk.Label(
            content_frame,
            text="📋 Conversion Log",
            font=("Microsoft YaHei", 12, "bold"),
            fg=COLORS['text'],
            bg=COLORS['surface']
        )
        log_label.pack(anchor="w", pady=(0, 5))
        
        # Log text area
        log_frame = tk.Frame(content_frame, bg=COLORS['surface'])
        log_frame.pack(fill="both", expand=True, pady=(0, 10))
        
        self.log_text = scrolledtext.ScrolledText(
            log_frame,
            height=15,
            font=("Consolas", 9),
            bg="#f8f9fa",
            fg=COLORS['text'],
            relief="flat",
            bd=5
        )
        self.log_text.pack(fill="both", expand=True, pady=(0, 10))
        
        # Log control buttons
        log_control_frame = tk.Frame(content_frame, bg=COLORS['surface'])
        log_control_frame.pack(fill="x", pady=(0, 0))
        
        clear_log_btn = tk.Button(
            log_control_frame,
            text="🗑️Clear Log",
            command=self.clear_log,
            font=("Microsoft YaHei", 10),
            bg=COLORS['warning'],
            fg="white",
            relief="flat",
            width=15,
            height=2,
            compound="left"
        )
        clear_log_btn.pack(side="left", padx=(0, 10))
        
        save_log_btn = tk.Button(
            log_control_frame,
            text="💾Save Log",
            command=self.save_log,
            font=("Microsoft YaHei", 10),
            bg=COLORS['info'],
            fg="white",
            relief="flat",
            width=15,
            height=2,
            compound="left"
        )
        save_log_btn.pack(side="left")
    
    def create_bottom_panel_english(self):
        # Bottom panel content
        content_frame = tk.Frame(self.bottom_frame, bg=COLORS['surface'])
        content_frame.pack(fill="both", expand=True, padx=15, pady=10)
        
        # Progress title
        progress_label = tk.Label(
            content_frame,
            text="📊 Conversion Progress",
            font=("Microsoft YaHei", 10, "bold"),
            fg=COLORS['text'],
            bg=COLORS['surface']
        )
        progress_label.pack(anchor="w", pady=(0, 5))
        
        # Progress bar
        self.progress_bar = ttk.Progressbar(
            content_frame,
            variable=self.progress_var,
            maximum=100,
            mode='determinate',
            length=400
        )
        self.progress_bar.pack(fill="x", pady=(0, 10))
        
        # Statistics frame
        stats_frame = tk.Frame(content_frame, bg=COLORS['surface'])
        stats_frame.pack(fill="x")
        
        # Status label (keep reference valid in English UI)
        self.status_label = tk.Label(
            stats_frame,
            text="✅ Ready",
            font=("Microsoft YaHei", 10, "bold"),
            fg=COLORS['secondary'],
            bg=COLORS['surface']
        )
        self.status_label.pack(side="left")

        # Statistics labels
        self.stats_label = tk.Label(
            stats_frame,
            text="📈 Convertible: 0 | ✅ Converted: 0 | ⏭️ Skipped: 0 | ❌ Errors: 0",
            font=("Microsoft YaHei", 9),
            fg=COLORS['text_light'],
            bg=COLORS['surface']
        )
        self.stats_label.pack(side="right")
        
        # Status indicators
        status_frame = tk.Frame(stats_frame, bg=COLORS['surface'])
        status_frame.pack(side="right")
        
        self.status_indicators = {
            'convertible': tk.Label(status_frame, text="🟢 Convertible: 0", font=("Microsoft YaHei", 8), fg=COLORS['text'], bg=COLORS['surface']),
            'converted': tk.Label(status_frame, text="🔵 Converted: 0", font=("Microsoft YaHei", 8), fg=COLORS['text'], bg=COLORS['surface']),
            'skipped': tk.Label(status_frame, text="🟡 Skipped: 0", font=("Microsoft YaHei", 8), fg=COLORS['text'], bg=COLORS['surface']),
            'errors': tk.Label(status_frame, text="🔴 Errors: 0", font=("Microsoft YaHei", 8), fg=COLORS['text'], bg=COLORS['surface'])
        }
        
        for indicator in self.status_indicators.values():
            indicator.pack(side="left", padx=(0, 10))

    def create_right_panel(self):
        # 右侧面板内容区域
        content_frame = tk.Frame(self.right_frame, bg=COLORS['surface'])
        content_frame.pack(fill="both", expand=True, padx=15, pady=15)
        
        # 日志标题
        log_label = tk.Label(
            content_frame,
            text="📋 转换日志",
            font=("Microsoft YaHei", 12, "bold"),
            fg=COLORS['text'],
            bg=COLORS['surface']
        )
        log_label.pack(anchor="w", pady=(0, 5))
        
        # 日志文本区域
        log_frame = tk.Frame(content_frame, bg=COLORS['surface'])
        log_frame.pack(fill="both", expand=True, pady=(0, 10))
        
        self.log_text = scrolledtext.ScrolledText(
            log_frame,
            height=15,
            font=("Consolas", 9),
            bg="#f8f9fa",
            fg=COLORS['text'],
            relief="flat",
            bd=5
        )
        self.log_text.pack(fill="both", expand=True, pady=(0, 10))
        
        # 日志控制按钮
        log_control_frame = tk.Frame(content_frame, bg=COLORS['surface'])
        log_control_frame.pack(fill="x", pady=(0, 0))
        
        clear_log_btn = tk.Button(
            log_control_frame,
            text="🗑️清空日志",
            command=self.clear_log,
            font=("Microsoft YaHei", 10),
            bg=COLORS['warning'],
            fg="white",
            relief="flat",
            width=12,
            height=2,
            compound="left"
        )
        clear_log_btn.pack(side="left", padx=(0, 10))
        
        save_log_btn = tk.Button(
            log_control_frame,
            text="💾保存日志",
            command=self.save_log,
            font=("Microsoft YaHei", 10),
            bg=COLORS['info'],
            fg="white",
            relief="flat",
            width=12,
            height=2,
            compound="left"
        )
        save_log_btn.pack(side="left")
        
    def create_bottom_panel(self):
        # 底部面板内容区域
        content_frame = tk.Frame(self.bottom_frame, bg=COLORS['surface'])
        content_frame.pack(fill="both", expand=True, padx=20, pady=10)
        
        # 进度标题
        progress_label = tk.Label(
            content_frame,
            text="📊 转换进度",
            font=("Microsoft YaHei", 12, "bold"),
            fg=COLORS['text'],
            bg=COLORS['surface']
        )
        progress_label.pack(anchor="w", pady=(0, 5))
        
        # 进度条
        progress_frame = tk.Frame(content_frame, bg=COLORS['surface'])
        progress_frame.pack(fill="x", pady=(0, 8))
        
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(
            progress_frame,
            variable=self.progress_var,
            maximum=100
        )
        self.progress_bar.pack(fill="x")
        
        # 状态信息
        status_frame = tk.Frame(content_frame, bg=COLORS['surface'])
        status_frame.pack(fill="x", pady=(5, 0))
        
        self.status_label = tk.Label(
            status_frame,
            text="✅ 就绪",
            font=("Microsoft YaHei", 11, "bold"),
            fg=COLORS['secondary'],
            bg=COLORS['surface']
        )
        self.status_label.pack(side="left")
        
        self.stats_label = tk.Label(
            status_frame,
            text="📈 可转换文件: 0 | ✅ 已转换: 0 | ⏭️ 跳过: 0 | ❌ 错误: 0",
            font=("Microsoft YaHei", 10),
            fg=COLORS['text_light'],
            bg=COLORS['surface']
        )
        self.stats_label.pack(side="right")
        
    def create_card_frame(self, parent, title=None):
        """创建现代化卡片样式框架"""
        card = tk.Frame(parent, bg=COLORS['surface'], relief='flat', bd=0)
        card.pack(fill="x", pady=(0, 20))
        
        # 添加阴影效果（通过边框模拟）
        shadow = tk.Frame(parent, bg=COLORS['border'], height=2)
        shadow.pack(fill="x", pady=(0, 18))
        
        if title:
            title_frame = tk.Frame(card, bg=COLORS['surface'])
            title_frame.pack(fill="x", padx=25, pady=(20, 10))
            
            title_label = tk.Label(title_frame, text=title, 
                                 font=('Segoe UI', 14, 'bold'),
                                 fg=COLORS['text'], bg=COLORS['surface'])
            title_label.pack(anchor="w")
            
            # 分隔线
            separator = tk.Frame(card, bg=COLORS['border'], height=1)
            separator.pack(fill="x", padx=25, pady=(0, 15))
        
        content_frame = tk.Frame(card, bg=COLORS['surface'])
        content_frame.pack(fill="both", expand=True, padx=25, pady=(0, 25))
        
        return content_frame
        
    def create_header(self, parent):
        """创建标题区域"""
        header_frame = tk.Frame(parent, bg=COLORS['background'])
        header_frame.pack(fill="x", pady=(0, 30))
        
        # 主标题
        title = tk.Label(header_frame, text="📄 Office格式批量转换工具",
                        font=('Segoe UI', 24, 'bold'),
                        fg=COLORS['primary'], bg=COLORS['background'])
        title.pack(anchor="w")
        
        # 副标题
        subtitle = tk.Label(header_frame, text="快速转换您的Office文档到现代格式",
                           font=('Segoe UI', 12),
                           fg=COLORS['text_light'], bg=COLORS['background'])
        subtitle.pack(anchor="w", pady=(5, 0))
        

        
    def create_modern_checkbox(self, parent, text, variable):
        """创建现代化复选框"""
        cb_frame = tk.Frame(parent, bg=COLORS['surface'])
        cb_frame.pack(fill="x", pady=8, padx=10)
        
        cb = tk.Checkbutton(cb_frame, text=text, variable=variable,
                           font=('Segoe UI', 11), fg=COLORS['text'],
                           bg=COLORS['surface'], activebackground=COLORS['surface'],
                           relief='flat', cursor='hand2')
        cb.pack(anchor="w")
        return cb_frame
        

        
    def setup_layout(self):
        # 新的布局使用pack管理器，不需要网格配置
        pass
        
    def browse_directory(self):
        directory = filedialog.askdirectory(title="选择要转换的目录")
        if directory:
            self.source_dir.set(directory)
            
    def log_message(self, message):
        """线程安全的日志记录"""
        self.log_queue.put(message)
        
    def update_progress(self, current, total):
        """线程安全地更新进度条和统计信息"""
        if total > 0:
            progress = (current / total) * 100
            self.progress_queue.put(progress)
            stats_text = (
                f"📈 可转换文件: {total} | 🔄 进度: {current}/{total} | "
                f"✅ 已转换: {self.converted_files} | ⏭️ 跳过: {self.skipped_files} | "
                f"⚠️ 冲突: {self.conflict_files} | ❌ 错误: {self.error_files} | "
                f"📁 归档失败: {self.archive_error_files}"
            )
            self.stats_queue.put(stats_text)

    def _schedule_ui(self, fn):
        """将 UI 更新回调投递到主线程队列，避免后台线程直接操作 Tkinter 控件"""
        if hasattr(self, "ui_queue") and self.ui_queue is not None:
            self.ui_queue.put(fn)

    def _is_cancelled(self):
        cancel_ev = getattr(self, "cancel_event", None)
        if cancel_ev is not None and cancel_ev.is_set():
            return True
        return not getattr(self, "is_converting", True)

    def _set_config_controls_enabled(self, enabled):
        """转换期间禁用左侧配置控件，结束后恢复原状态"""
        if not hasattr(self, "left_frame") or self.left_frame is None:
            return
        if not enabled:
            self._disabled_widgets_backup = []
            stop_btn = getattr(self, "stop_button", None)
            start_btn = getattr(self, "start_button", None)

            def _disable_children(parent):
                for child in parent.winfo_children():
                    if child in (stop_btn, start_btn):
                        continue
                    if isinstance(child, (tk.Entry, tk.Button, tk.Checkbutton, tk.Radiobutton)):
                        try:
                            prev_state = str(child.cget("state"))
                            self._disabled_widgets_backup.append((child, prev_state))
                            child.config(state=tk.DISABLED)
                        except tk.TclError:
                            pass
                    _disable_children(child)

            _disable_children(self.left_frame)
        else:
            for widget, prev_state in self._disabled_widgets_backup:
                try:
                    widget.config(state=prev_state)
                except tk.TclError:
                    pass
            self._disabled_widgets_backup = []

    def is_task_running(self):
        """任务是否正在运行或正在停止清理中（不依赖按钮状态）。"""
        t = getattr(self, "conversion_thread", None)
        return bool(getattr(self, "is_converting", False) or (t is not None and t.is_alive()))

    def _set_language_menu_enabled(self, enabled):
        menubar = getattr(self, "menubar", None)
        idx = getattr(self, "language_menu_index", None)
        if menubar is None or idx is None:
            return
        try:
            menubar.entryconfig(idx, state=tk.NORMAL if enabled else tk.DISABLED)
        except tk.TclError:
            pass

    def _safe_set_status(self, text, fg):
        lbl = getattr(self, "status_label", None)
        if lbl is not None:
            try:
                if lbl.winfo_exists():
                    lbl.config(text=text, fg=fg)
            except tk.TclError:
                pass

    def _safe_config_button(self, attr, **kwargs):
        btn = getattr(self, attr, None)
        if btn is not None:
            try:
                if btn.winfo_exists():
                    btn.config(**kwargs)
            except tk.TclError:
                pass

    def _cancel_after_jobs(self):
        """取消所有尚未执行的 after() 定时任务。"""
        for attr in ("_log_after_id", "_init_stats_after_id", "_close_poll_after_id"):
            job_id = getattr(self, attr, None)
            if job_id is not None:
                try:
                    self.root.after_cancel(job_id)
                except (tk.TclError, Exception):
                    pass
                setattr(self, attr, None)

    def _destroy_root_safely(self):
        self._cancel_after_jobs()
        try:
            if self.root.winfo_exists():
                self.root.destroy()
        except tk.TclError:
            pass

    def on_closing(self):
        """安全关闭窗口：任务运行中先确认，再非阻塞等待后台资源释放后销毁。"""
        if self.is_task_running():
            if not messagebox.askokcancel("退出确认", "转换正在进行中，确定要停止任务并等待清理完成后退出吗？"):
                return
            self._closing = True
            self.cancel_event.set()
            self.is_converting = False
            self._safe_set_status("⏸️ 正在停止并等待清理完成...", COLORS['warning'])
            self._safe_config_button("stop_button", state=tk.DISABLED, bg=COLORS['border'])
            self._poll_close_when_idle()
        else:
            self._destroy_root_safely()

    def _poll_close_when_idle(self):
        t = getattr(self, "conversion_thread", None)
        if t is not None and t.is_alive():
            try:
                if self.root.winfo_exists():
                    self._close_poll_after_id = self.root.after(50, self._poll_close_when_idle)
            except tk.TclError:
                pass
            return
        self._destroy_root_safely()

    def update_log(self):
        """在主线程中处理日志、进度、统计和 UI 回调队列"""
        self._log_after_id = None
        if getattr(self, "_closing", False):
            return
        try:
            if not self.root.winfo_exists():
                return
        except tk.TclError:
            return

        try:
            while True:
                message = self.log_queue.get_nowait()
                if self.log_text.winfo_exists():
                    self.log_text.insert(tk.END, message + "\n")
                    self.log_text.see(tk.END)
        except (queue.Empty, tk.TclError):
            pass

        try:
            while True:
                progress = self.progress_queue.get_nowait()
                self.progress_var.set(progress)
        except (queue.Empty, tk.TclError):
            pass

        try:
            while True:
                stats_text = self.stats_queue.get_nowait()
                if self.stats_label.winfo_exists():
                    self.stats_label.config(text=stats_text)
        except (queue.Empty, tk.TclError):
            pass

        if hasattr(self, "ui_queue"):
            try:
                while True:
                    callback = self.ui_queue.get_nowait()
                    callback()
            except (queue.Empty, tk.TclError):
                pass

        # 继续定时更新
        try:
            if not getattr(self, "_closing", False) and self.root.winfo_exists():
                self._log_after_id = self.root.after(100, self.update_log)
        except tk.TclError:
            pass
        
    def clear_log(self):
        self.log_text.delete(1.0, tk.END)
        
    def save_log(self):
        filename = filedialog.asksaveasfilename(
            defaultextension=".txt",
            filetypes=[("文本文件", "*.txt"), ("所有文件", "*.*")],
            title="保存日志文件"
        )
        if filename:
            try:
                with open(filename, 'w', encoding='utf-8') as f:
                    f.write(self.log_text.get(1.0, tk.END))
                messagebox.showinfo("成功", "日志已保存")
            except Exception as e:
                messagebox.showerror("错误", f"保存日志失败: {e}")
                
    def start_conversion(self):
        if self.is_task_running():
            self.log_message("⚠️ 已有转换任务正在运行或正在停止，请勿重复启动。")
            return

        if not self.source_dir.get():
            messagebox.showerror("错误", "请选择要转换的目录")
            return
            
        if not os.path.exists(self.source_dir.get()):
            messagebox.showerror("错误", "选择的目录不存在")
            return
            
        if not self.convert_doc.get() and not self.convert_xls.get():
            messagebox.showerror("错误", "请至少选择一种转换类型")
            return

        if self.use_custom_archive.get():
            if not self.custom_archive_dir.get():
                messagebox.showerror("错误", "请先选择自定义备份文件夹")
                return
            ok, reason = validate_archive_dir(self.source_dir.get(), self.custom_archive_dir.get())
            if not ok:
                messagebox.showerror("错误", reason)
                return

        if self.overwrite_original.get():
            confirmed = messagebox.askyesno(
                "确认删除原文件",
                "您选择了「转换后直接覆盖原文件」。\n\n"
                "• 仅在本次成功转换、校验并发布新文件后才会删除原文件。\n"
                "• 跳过、失败或目标冲突时不会删除原文件。\n"
                "• 含宏文档转换后可能丢失宏，删除操作不可撤销。\n\n"
                "确定继续吗？",
            )
            if not confirmed:
                return
            
        # 生成不可变任务配置快照（运行期间不再重读界面变量）
        config = self.build_conversion_config()
        self.active_config = config

        # 更新UI状态与取消事件
        self.cancel_event.clear()
        self.is_converting = True
        self._set_config_controls_enabled(False)
        self._set_language_menu_enabled(False)
        self._safe_config_button("start_button", state=tk.DISABLED, bg=COLORS['border'])
        self._safe_config_button("stop_button", state=tk.NORMAL, bg=COLORS['danger'])
        self._safe_set_status("🔄 正在转换...", COLORS['warning'])
        self.progress_var.set(0)

        # 清空统计
        self.total_files = 0
        self.converted_files = 0
        self.skipped_files = 0
        self.error_files = 0
        self.archive_error_files = 0
        self.conflict_files = 0

        # 初始化统计显示
        initial_stats = "📈 可转换文件: 0 | 🔄 进度: 0/0 | ✅ 已转换: 0 | ⏭️ 跳过: 0 | ⚠️ 冲突: 0 | ❌ 错误: 0 | 📁 归档失败: 0"
        self.stats_queue.put(initial_stats)

        # 在新线程中执行转换（传入不可变配置快照）
        self.conversion_thread = Thread(target=self.run_conversion, args=(config,), daemon=True)
        self.conversion_thread.start()

    def stop_conversion(self):
        self.cancel_event.set()
        self.is_converting = False
        self.status_label.config(text="⏸️ 正在停止...", fg=COLORS['warning'])

    def run_conversion(self, config=None):
        cfg = config if config is not None else self.build_conversion_config()
        try:
            self.log_message(f"🚀 开始转换目录: {cfg.source_dir}")

            old_files_path = cfg.archive_dir
            if cfg.original_mode == "archive" and old_files_path:
                if not os.path.exists(old_files_path):
                    try:
                        os.makedirs(old_files_path)
                        self.log_message(f"创建备份文件夹: {old_files_path}")
                    except OSError as e:
                        self.log_message(f"错误：无法创建备份文件夹 '{old_files_path}': {e}")
                        old_files_path = None
            elif cfg.original_mode == "delete":
                self.log_message("⚠️ 注意：已确认删除模式，仅在本次成功发布后删除原件")
            else:
                self.log_message("ℹ️ 原件策略：保留原件")

            effective_cfg = ConversionConfig(
                source_dir=cfg.source_dir,
                convert_doc=cfg.convert_doc,
                convert_xls=cfg.convert_xls,
                preserve_timestamps=cfg.preserve_timestamps,
                original_mode=cfg.original_mode if (cfg.original_mode != "archive" or old_files_path) else "keep",
                archive_dir=old_files_path,
                excluded_dirs=cfg.excluded_dirs,
                export_markdown=cfg.export_markdown,
                markdown_only=cfg.markdown_only,
                markdown_dir=cfg.markdown_dir,
            )

            # 统计文件数量（使用与执行相同的快照配置）
            self.count_files(config=effective_cfg)
            self.log_message(f"📊 统计完成，共找到 {self.total_files} 个文件需要转换")
            self.update_stats()

            current_file = 0
            fresh_outputs = {} if effective_cfg.export_markdown else None

            if effective_cfg.convert_doc and not self._is_cancelled():
                current_file = self.convert_doc_files(
                    effective_cfg.source_dir,
                    effective_cfg.archive_dir,
                    current_file,
                    config=effective_cfg,
                    fresh_outputs=fresh_outputs,
                )

            if effective_cfg.convert_xls and not self._is_cancelled():
                current_file = self.convert_xls_files(
                    effective_cfg.source_dir,
                    effective_cfg.archive_dir,
                    current_file,
                    config=effective_cfg,
                    fresh_outputs=fresh_outputs,
                )

            if effective_cfg.export_markdown and not self._is_cancelled():
                from office_converter import export_markdown_batch

                export_markdown_batch(
                    effective_cfg.source_dir,
                    markdown_root=effective_cfg.markdown_dir,
                    only_markdown=False,
                    fresh_outputs=fresh_outputs,
                    excluded_dirs=effective_cfg.excluded_dirs,
                    log_fn=self.log_message,
                )

            if not self._is_cancelled():
                self.log_message("🎉 转换完成！")
                completion_message = (
                    f"转换任务已完成！\n\n📊 转换统计：\n"
                    f"• 可转换文件数：{self.total_files}\n"
                    f"• 成功转换：{self.converted_files}\n"
                    f"• 跳过文件：{self.skipped_files}\n"
                    f"• 目标冲突：{self.conflict_files}\n"
                    f"• 转换错误：{self.error_files}\n"
                    f"• 归档失败：{self.archive_error_files}"
                )
                self._schedule_ui(lambda: self._safe_set_status("✅ 转换完成", COLORS['secondary']))
                self._schedule_ui(lambda msg=completion_message: messagebox.showinfo("转换完成", msg))
            else:
                self.log_message("⏹️ 转换已停止（未执行的原件处理已取消）")
                self._schedule_ui(lambda: self._safe_set_status("⏹️ 已停止", COLORS['text_light']))

        except Exception as e:
            err_text = str(e)
            self.log_message(f"❌ 转换过程中发生错误: {err_text}")
            self._schedule_ui(lambda: self._safe_set_status("❌ 转换失败", COLORS['danger']))
        finally:
            self.is_converting = False
            self.active_config = None
            self.update_stats()
            self._schedule_ui(lambda: self._set_config_controls_enabled(True))
            self._schedule_ui(lambda: self._set_language_menu_enabled(True))
            self._schedule_ui(lambda: self._safe_config_button("start_button", state=tk.NORMAL, bg=COLORS['secondary']))
            self._schedule_ui(lambda: self._safe_config_button("stop_button", state=tk.DISABLED, bg=COLORS['border']))

    def build_conversion_config(self, source_dir=None, archive_dir=None):
        """构建不可变的任务配置快照。"""
        src = source_dir if source_dir is not None else self.source_dir.get()
        mode = self._get_original_handling_mode()
        resolved_archive = archive_dir
        if resolved_archive is None and mode == "archive":
            if self.use_custom_archive.get() and self.custom_archive_dir.get():
                resolved_archive = self.custom_archive_dir.get()
            elif self.archive_originals.get() and src:
                resolved_archive = os.path.join(src, DEFAULT_ARCHIVE_DIR_NAME)

        excluded = []
        if src:
            excluded.append(os.path.join(src, DEFAULT_ARCHIVE_DIR_NAME))
        if resolved_archive:
            excluded.append(resolved_archive)

        export_md = bool(self.export_markdown.get()) if hasattr(self, "export_markdown") else False
        md_dir = os.path.join(src, "Markdown") if (export_md and src) else None
        if md_dir:
            excluded.append(md_dir)

        return ConversionConfig(
            source_dir=src,
            convert_doc=bool(self.convert_doc.get()),
            convert_xls=bool(self.convert_xls.get()),
            preserve_timestamps=bool(self.preserve_timestamps.get()),
            original_mode=mode,
            archive_dir=resolved_archive,
            excluded_dirs=tuple(excluded),
            export_markdown=export_md,
            markdown_dir=md_dir,
        )

    def check_or_install_libreoffice(self):
        """检测系统是否安装 LibreOffice；未安装时引导通过 winget 一键安装或打开官网。"""
        import shutil
        import subprocess
        import webbrowser

        try:
            from libreoffice_backend import discover_soffice
            soffice_path = discover_soffice()
        except Exception as e:
            messagebox.showerror("错误", f"检测 LibreOffice 失败：{e}")
            return

        is_en = self.language.get() == "English"
        if soffice_path:
            if is_en:
                messagebox.showinfo(
                    "LibreOffice Detected",
                    f"LibreOffice is already installed:\n\n{soffice_path}\n\n"
                    "You can use CLI flag: --engine libreoffice",
                )
            else:
                messagebox.showinfo(
                    "已检测到 LibreOffice",
                    f"本机已安装 LibreOffice：\n\n{soffice_path}\n\n"
                    "可直接通过命令行参数 --engine libreoffice 转换 .wps/.et/.dps/.ppt。",
                )
            return

        has_winget = shutil.which("winget") is not None
        if has_winget:
            ask_title = "Install LibreOffice" if is_en else "安装 LibreOffice"
            ask_msg = (
                "LibreOffice is not installed. Run winget in a new terminal window to install it automatically?\n\n"
                "Command: winget install --id TheDocumentFoundation.LibreOffice -e"
                if is_en
                else "未检测到 LibreOffice（用于转换 .wps / .et / .dps / .ppt）。\n\n"
                "是否打开新窗口通过 Windows 自带 winget 自动下载安装？\n"
                "命令：winget install --id TheDocumentFoundation.LibreOffice -e"
            )
            if messagebox.askyesno(ask_title, ask_msg):
                try:
                    subprocess.Popen(
                        [
                            "cmd",
                            "/k",
                            "winget install --id TheDocumentFoundation.LibreOffice -e --accept-package-agreements --accept-source-agreements",
                        ],
                        creationflags=getattr(subprocess, "CREATE_NEW_CONSOLE", 0),
                    )
                    self.log_message("🚀 已启动 winget 安装 LibreOffice，请在新打开的窗口中查看进度。")
                except Exception as e:
                    messagebox.showerror("错误", f"启动 winget 失败：{e}")
        else:
            ask_title = "Download LibreOffice" if is_en else "下载 LibreOffice"
            ask_msg = (
                "LibreOffice is not installed and winget is unavailable. Open the official download page?"
                if is_en
                else "未检测到 LibreOffice，且当前系统不可用 winget。\n是否打开 LibreOffice 官方下载页面？"
            )
            if messagebox.askyesno(ask_title, ask_msg):
                webbrowser.open("https://www.libreoffice.org/download/download-libreoffice/")

    def _get_original_handling_mode(self):
        if hasattr(self, "overwrite_original") and self.overwrite_original.get():
            return "delete"
        if self.archive_originals.get() or self.use_custom_archive.get():
            return "archive"
        return "keep"

    def _get_excluded_dirs(self, old_files_path=None):
        excluded = []
        src_dir = self.source_dir.get()
        if src_dir:
            excluded.append(os.path.join(src_dir, DEFAULT_ARCHIVE_DIR_NAME))
        if self.use_custom_archive.get() and self.custom_archive_dir.get():
            excluded.append(self.custom_archive_dir.get())
        if old_files_path:
            excluded.append(old_files_path)
        return excluded

    def count_files(self, config=None):
        """统一扫描并统计需要转换的文件数量（排除归档、临时目录及 ~$ 文件）"""
        if config is not None:
            targets = scan_convertible_files(
                config.source_dir,
                include_doc=config.convert_doc,
                include_xls=config.convert_xls,
                excluded_dirs=config.excluded_dirs,
            )
        else:
            targets = scan_convertible_files(
                self.source_dir.get(),
                include_doc=self.convert_doc.get(),
                include_xls=self.convert_xls.get(),
                excluded_dirs=self._get_excluded_dirs(),
            )
        self.total_files = len(targets)

    def update_stats(self):
        """更新统计信息"""
        stats_text = (
            f"📈 可转换文件: {self.total_files} | ✅ 已转换: {self.converted_files} | "
            f"⏭️ 跳过: {self.skipped_files} | ⚠️ 冲突: {self.conflict_files} | "
            f"❌ 错误: {self.error_files} | 📁 归档失败: {self.archive_error_files}"
        )
        self.stats_queue.put(stats_text)

    def create_old_files_folder(self, source_directory):
        old_files_path = os.path.join(source_directory, DEFAULT_ARCHIVE_DIR_NAME)
        if not os.path.exists(old_files_path):
            try:
                os.makedirs(old_files_path)
                self.log_message(f"创建备份文件夹: {old_files_path}")
            except OSError as e:
                self.log_message(f"错误：无法创建文件夹 '{old_files_path}': {e}")
                return None
        return old_files_path

    def set_file_times(self, target_path, source_path, preserve_timestamps=None):
        should_preserve = self.preserve_timestamps.get() if preserve_timestamps is None else preserve_timestamps
        if not should_preserve:
            return
        set_file_times_safe(target_path, source_path, log_fn=self.log_message)

    def convert_doc_files(self, source_directory, old_files_path, current_file, config=None, fresh_outputs=None):
        if self._is_cancelled():
            return current_file

        cfg = config if config is not None else self.build_conversion_config(
            source_dir=source_directory,
            archive_dir=old_files_path,
        )
        mode = cfg.original_mode
        archive_root = cfg.archive_dir
        excluded_dirs = cfg.excluded_dirs
        preserve_ts = cfg.preserve_timestamps
        cancel_ev = getattr(self, "cancel_event", None)

        self.log_message("开始处理 DOC 文件...")
        word_app = None
        owns_word = False
        targets = scan_convertible_files(
            source_directory,
            include_doc=True,
            include_xls=False,
            excluded_dirs=excluded_dirs,
        )
        if not targets:
            self.log_message("未找到需要转换的 DOC 文件，不启动 Word/WPS。")
            return current_file

        try:
            pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
            word_app, owns_word = create_isolated_office_app(
                win32com.client, "Word.Application", log_fn=self.log_message
            )
            if not owns_word:
                self.log_message(
                    "❌ 无法确认 Word/WPS 实例为本次任务独享，已安全停止 DOC 转换。"
                    "请先保存并关闭已打开的 Word/WPS 后重试。"
                    " (Cannot confirm exclusive Word/WPS instance. Please save and close it, then retry.)"
                )
                return current_file
            word_app.Visible = False
            word_app.DisplayAlerts = 0

            for _, doc_file_path in targets:
                # 检查点 1：每个文件开始前检查取消状态
                if self._is_cancelled():
                    self.log_message("⏹️ 检测到取消指令，停止处理后续 DOC 文件")
                    break

                current_file += 1
                self.update_progress(current_file, self.total_files)
                docx_file_path = os.path.normpath(os.path.splitext(doc_file_path)[0] + ".docx")
                file = os.path.basename(doc_file_path)
                self.log_message(f"处理: {doc_file_path}")

                if not os.path.exists(doc_file_path):
                    self.log_message(f"跳过（文件不存在）: {doc_file_path}")
                    self.skipped_files += 1
                    self.update_stats()
                    continue

                if os.path.exists(docx_file_path):
                    self.log_message(f"跳过（目标文件已存在，保留原件）: {docx_file_path}")
                    self.skipped_files += 1
                    self.update_stats()
                    continue

                doc = None
                staging_dir = None
                converted_ok = False
                published_ok = False

                try:
                    staging_dir, staged_output = create_staging_dir(docx_file_path)
                    normalized_doc_path = doc_file_path.replace('/', '\\')
                    doc = word_app.Documents.Open(normalized_doc_path, ReadOnly=True, PasswordDocument="")
                    doc.SaveAs2(staged_output, FileFormat=12)
                    doc.Close(SaveChanges=0)
                    doc = None

                    # 检查点 2：Office 保存并关闭后检查取消状态
                    if self._is_cancelled():
                        self.log_message(f"⏹️ 任务已取消，放弃发布并清理临时文件: {doc_file_path}")
                        break

                    valid, reason = validate_ooxml_file(staged_output, "doc")
                    if not valid:
                        self.log_message(f"错误（输出校验失败，已保留原件）: {doc_file_path} - {reason}")
                        self.error_files += 1
                        self.update_stats()
                        continue

                    # 检查点 3：最终发布目标文件前检查取消状态
                    if self._is_cancelled():
                        self.log_message(f"⏹️ 任务已取消，放弃发布并保留原件: {doc_file_path}")
                        break

                    pub_status, pub_msg = publish_without_overwrite(staged_output, docx_file_path)
                    if pub_status == "conflict":
                        self.log_message(f"冲突（已保留原件与现有目标）: {pub_msg}")
                        self.conflict_files += 1
                        self.update_stats()
                        continue
                    if pub_status != "published":
                        self.log_message(f"错误（发布失败，已保留原件）: {pub_msg}")
                        self.error_files += 1
                        self.update_stats()
                        continue

                    converted_ok = True
                    published_ok = True
                    if fresh_outputs is not None:
                        fresh_outputs[os.path.normpath(doc_file_path)] = os.path.normpath(docx_file_path)
                    self.log_message(f"转换成功: {docx_file_path}")
                    self.set_file_times(docx_file_path, doc_file_path, preserve_timestamps=preserve_ts)
                    self.converted_files += 1
                    self.update_stats()

                except pythoncom.com_error as ce:
                    error_message = str(ce).lower()
                    if "password" in error_message or "密码" in error_message:
                        self.log_message(f"跳过（密码保护，保留原件）: {doc_file_path}")
                    else:
                        self.log_message(f"跳过（无法打开，保留原件）: {doc_file_path} - {ce}")
                    self.skipped_files += 1
                    self.update_stats()
                except Exception as e:
                    self.log_message(f"错误（已保留原件）: {doc_file_path} - {e}")
                    self.error_files += 1
                    self.update_stats()
                finally:
                    if doc:
                        try:
                            doc.Close(SaveChanges=0)
                        except Exception:
                            pass
                    if staging_dir:
                        cleanup_staging_dir(staging_dir)

                # 检查点 4：执行归档或删除原件前检查取消状态
                if converted_ok and published_ok:
                    if self._is_cancelled():
                        self.log_message(f"⏹️ 任务已取消，已发布成果保留，跳过原件处理: {doc_file_path}")
                        break

                    status, detail = handle_original_file(
                        doc_file_path,
                        source_directory,
                        mode=mode,
                        archive_root=archive_root,
                        conversion_succeeded=converted_ok,
                        target_published=published_ok,
                        cancel_event=cancel_ev,
                    )
                    if status == "archived":
                        self.log_message(f"已备份: {detail}")
                    elif status == "deleted":
                        self.log_message(f"已覆盖（删除原件）: {file}")
                    elif status == "archive_error":
                        self.archive_error_files += 1
                        self.log_message(f"归档/原件处理失败（已保留成果和原件）: {detail}")
                        self.update_stats()

        except Exception as e:
            self.log_message(f"DOC转换过程中发生错误: {e}")
        finally:
            safe_quit_office_app(word_app, owns_word, prog_id="Word.Application", log_fn=self.log_message)
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

        return current_file

    def convert_xls_files(self, source_directory, old_files_path, current_file, config=None, fresh_outputs=None):
        if self._is_cancelled():
            return current_file

        cfg = config if config is not None else self.build_conversion_config(
            source_dir=source_directory,
            archive_dir=old_files_path,
        )
        mode = cfg.original_mode
        archive_root = cfg.archive_dir
        excluded_dirs = cfg.excluded_dirs
        preserve_ts = cfg.preserve_timestamps
        cancel_ev = getattr(self, "cancel_event", None)

        self.log_message("开始处理 XLS 文件...")
        excel_app = None
        owns_excel = False
        targets = scan_convertible_files(
            source_directory,
            include_doc=False,
            include_xls=True,
            excluded_dirs=excluded_dirs,
        )
        if not targets:
            self.log_message("未找到需要转换的 XLS 文件，不启动 Excel/WPS。")
            return current_file

        try:
            pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
            excel_app, owns_excel = create_isolated_office_app(
                win32com.client, "Excel.Application", log_fn=self.log_message
            )
            if not owns_excel:
                self.log_message(
                    "❌ 无法确认 Excel/WPS 实例为本次任务独享，已安全停止 XLS 转换。"
                    "请先保存并关闭已打开的 Excel/WPS 后重试。"
                    " (Cannot confirm exclusive Excel/WPS instance. Please save and close it, then retry.)"
                )
                return current_file
            excel_app.DisplayAlerts = False

            for _, xls_file_path in targets:
                # 检查点 1：每个文件开始前检查取消状态
                if self._is_cancelled():
                    self.log_message("⏹️ 检测到取消指令，停止处理后续 XLS 文件")
                    break

                current_file += 1
                self.update_progress(current_file, self.total_files)
                xlsx_file_path = os.path.normpath(os.path.splitext(xls_file_path)[0] + ".xlsx")
                file = os.path.basename(xls_file_path)
                self.log_message(f"处理: {xls_file_path}")

                if not os.path.exists(xls_file_path):
                    self.log_message(f"跳过（文件不存在）: {xls_file_path}")
                    self.skipped_files += 1
                    self.update_stats()
                    continue

                if os.path.exists(xlsx_file_path):
                    self.log_message(f"跳过（目标文件已存在，保留原件）: {xlsx_file_path}")
                    self.skipped_files += 1
                    self.update_stats()
                    continue

                workbook = None
                staging_dir = None
                converted_ok = False
                published_ok = False

                try:
                    staging_dir, staged_output = create_staging_dir(xlsx_file_path)
                    normalized_xls_path = xls_file_path.replace('/', '\\')
                    workbook = excel_app.Workbooks.Open(
                        normalized_xls_path,
                        UpdateLinks=0,
                        ReadOnly=True,
                        Format=None,
                        Password="",
                        IgnoreReadOnlyRecommended=True,
                    )
                    if hasattr(workbook, "HasPassword") and workbook.HasPassword:
                        self.log_message(f"跳过（密码保护，保留原件）: {xls_file_path}")
                        workbook.Close(SaveChanges=False)
                        workbook = None
                        self.skipped_files += 1
                        self.update_stats()
                        continue

                    workbook.SaveAs(staged_output, FileFormat=51)
                    workbook.Close(SaveChanges=False)
                    workbook = None

                    # 检查点 2：Office 保存并关闭后检查取消状态
                    if self._is_cancelled():
                        self.log_message(f"⏹️ 任务已取消，放弃发布并清理临时文件: {xls_file_path}")
                        break

                    valid, reason = validate_ooxml_file(staged_output, "xls")
                    if not valid:
                        self.log_message(f"错误（输出校验失败，已保留原件）: {xls_file_path} - {reason}")
                        self.error_files += 1
                        self.update_stats()
                        continue

                    # 检查点 3：最终发布目标文件前检查取消状态
                    if self._is_cancelled():
                        self.log_message(f"⏹️ 任务已取消，放弃发布并保留原件: {xls_file_path}")
                        break

                    pub_status, pub_msg = publish_without_overwrite(staged_output, xlsx_file_path)
                    if pub_status == "conflict":
                        self.log_message(f"冲突（已保留原件与现有目标）: {pub_msg}")
                        self.conflict_files += 1
                        self.update_stats()
                        continue
                    if pub_status != "published":
                        self.log_message(f"错误（发布失败，已保留原件）: {pub_msg}")
                        self.error_files += 1
                        self.update_stats()
                        continue

                    converted_ok = True
                    published_ok = True
                    if fresh_outputs is not None:
                        fresh_outputs[os.path.normpath(xls_file_path)] = os.path.normpath(xlsx_file_path)
                    self.log_message(f"转换成功: {xlsx_file_path}")
                    self.set_file_times(xlsx_file_path, xls_file_path, preserve_timestamps=preserve_ts)
                    self.converted_files += 1
                    self.update_stats()

                except pythoncom.com_error as ce:
                    error_message = str(ce).lower()
                    if "password" in error_message or "密码" in error_message:
                        self.log_message(f"跳过（密码保护，保留原件）: {xls_file_path}")
                    else:
                        self.log_message(f"跳过（无法打开，保留原件）: {xls_file_path} - {ce}")
                    self.skipped_files += 1
                    self.update_stats()
                except Exception as e:
                    self.log_message(f"错误（已保留原件）: {xls_file_path} - {e}")
                    self.error_files += 1
                    self.update_stats()
                finally:
                    if workbook:
                        try:
                            workbook.Close(SaveChanges=False)
                        except Exception:
                            pass
                    if staging_dir:
                        cleanup_staging_dir(staging_dir)

                # 检查点 4：执行归档或删除原件前检查取消状态
                if converted_ok and published_ok:
                    if self._is_cancelled():
                        self.log_message(f"⏹️ 任务已取消，已发布成果保留，跳过原件处理: {xls_file_path}")
                        break

                    status, detail = handle_original_file(
                        xls_file_path,
                        source_directory,
                        mode=mode,
                        archive_root=archive_root,
                        conversion_succeeded=converted_ok,
                        target_published=published_ok,
                        cancel_event=cancel_ev,
                    )
                    if status == "archived":
                        self.log_message(f"已备份: {detail}")
                    elif status == "deleted":
                        self.log_message(f"已覆盖（删除原件）: {file}")
                    elif status == "archive_error":
                        self.archive_error_files += 1
                        self.log_message(f"归档/原件处理失败（已保留成果和原件）: {detail}")
                        self.update_stats()

        except Exception as e:
            self.log_message(f"XLS转换过程中发生错误: {e}")
        finally:
            safe_quit_office_app(excel_app, owns_excel, prog_id="Excel.Application", log_fn=self.log_message)
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

        return current_file

def main():
    root = tk.Tk()
    app = OfficeConverterGUI(root)
    
    # 设置窗口关闭事件（非阻塞等待后台资源释放）
    root.protocol("WM_DELETE_WINDOW", app.on_closing)
    
    # 居中显示窗口
    root.update_idletasks()
    width = root.winfo_width()
    height = root.winfo_height()
    x = (root.winfo_screenwidth() // 2) - (width // 2)
    y = (root.winfo_screenheight() // 2) - (height // 2)
    root.geometry(f"{width}x{height}+{x}+{y}")
    
    root.mainloop()

if __name__ == "__main__":
    main()