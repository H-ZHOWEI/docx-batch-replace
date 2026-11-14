import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from docx import Document
import os
import sys
import shutil
from datetime import datetime
import re
import threading
from pathlib import Path
import queue

APP_VERSION = "1.1.0"


def resource_path(name):
    """取打包进 exe 的资源路径（开发环境则取脚本所在目录）"""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, name)


def iter_doc_paragraphs(doc, tables=True, headers=True, footers=True):
    """按“正文 → 表格 → 页眉 → 页脚”的顺序遍历文档里的所有段落"""
    for paragraph in doc.paragraphs:
        yield paragraph
    if tables:
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        yield paragraph
    if headers:
        for section in doc.sections:
            for paragraph in section.header.paragraphs:
                yield paragraph
    if footers:
        for section in doc.sections:
            for paragraph in section.footer.paragraphs:
                yield paragraph


class WordBatchProcessorGUI:
    def __init__(self, root):
        self.root = root
        self.root.title(f"Word文档批量处理器 v{APP_VERSION}")
        self.root.geometry("900x700")

        # 初始化按钮引用
        self.start_button = None
        self.stop_button = None
        self.processing_thread = None
        self.stop_processing_requested = False

        # 创建队列用于线程间通信
        self.log_queue = queue.Queue()

        # 完整日志记录（级别筛选时用于重新渲染）
        self.log_records = []

        # 是否被用户中途停止
        self.stopped_by_user = False

        # 创建主框架
        self.create_widgets()

        # 开始检查日志队列
        self.check_queue()

    def create_widgets(self):
        # 创建选项卡
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # 创建主要选项卡
        self.tab_main = ttk.Frame(self.notebook)
        self.tab_advanced = ttk.Frame(self.notebook)
        self.tab_log = ttk.Frame(self.notebook)
        self.tab_help = ttk.Frame(self.notebook)

        self.notebook.add(self.tab_main, text="批量处理")
        self.notebook.add(self.tab_advanced, text="高级设置")
        self.notebook.add(self.tab_log, text="处理日志")
        self.notebook.add(self.tab_help, text="使用帮助")

        # 设置主选项卡
        self.setup_main_tab()
        # 设置高级选项卡
        self.setup_advanced_tab()
        # 设置日志选项卡
        self.setup_log_tab()
        # 设置帮助选项卡
        self.setup_help_tab()

        # 状态栏
        self.setup_status_bar()

    def setup_main_tab(self):
        # 文件夹选择
        folder_frame = ttk.LabelFrame(self.tab_main, text="文件夹设置", padding=10)
        folder_frame.pack(fill=tk.X, padx=10, pady=5)

        ttk.Label(folder_frame, text="选择文件夹:").grid(row=0, column=0, sticky=tk.W, pady=5)

        self.folder_path = tk.StringVar()
        self.folder_entry = ttk.Entry(folder_frame, textvariable=self.folder_path, width=50)
        self.folder_entry.grid(row=0, column=1, padx=5, pady=5)

        ttk.Button(folder_frame, text="浏览...", command=self.browse_folder).grid(row=0, column=2, padx=5)

        # 文本替换设置
        replace_frame = ttk.LabelFrame(self.tab_main, text="文本替换设置", padding=10)
        replace_frame.pack(fill=tk.X, padx=10, pady=5)

        ttk.Label(replace_frame, text="查找内容:").grid(row=0, column=0, sticky=tk.W, pady=5)
        self.find_text = tk.StringVar(value="每周处理故障80个")
        ttk.Entry(replace_frame, textvariable=self.find_text, width=40).grid(row=0, column=1, padx=5, pady=5)

        ttk.Label(replace_frame, text="替换为:").grid(row=1, column=0, sticky=tk.W, pady=5)
        self.replace_text = tk.StringVar(value="每周处理故障100个")
        ttk.Entry(replace_frame, textvariable=self.replace_text, width=40).grid(row=1, column=1, padx=5, pady=5)

        # 选项设置
        options_frame = ttk.LabelFrame(self.tab_main, text="处理选项", padding=10)
        options_frame.pack(fill=tk.X, padx=10, pady=5)

        self.backup_var = tk.BooleanVar(value=True)
        self.recursive_var = tk.BooleanVar(value=True)
        self.preserve_format_var = tk.BooleanVar(value=True)

        ttk.Checkbutton(options_frame, text="创建备份文件", variable=self.backup_var).grid(
            row=0, column=0, sticky=tk.W, padx=5, pady=2)
        ttk.Checkbutton(options_frame, text="包含子文件夹", variable=self.recursive_var).grid(
            row=0, column=1, sticky=tk.W, padx=5, pady=2)
        ttk.Checkbutton(options_frame, text="保留文本格式", variable=self.preserve_format_var).grid(
            row=0, column=2, sticky=tk.W, padx=5, pady=2)

        # 文件类型选择
        filetype_frame = ttk.Frame(options_frame)
        filetype_frame.grid(row=1, column=0, columnspan=3, sticky=tk.W, pady=5)

        ttk.Label(filetype_frame, text="文件类型:").pack(side=tk.LEFT, padx=5)

        self.filetype_var = tk.StringVar(value="docx")
        ttk.Radiobutton(filetype_frame, text="仅处理.docx文件", variable=self.filetype_var,
                        value="docx").pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(filetype_frame, text="处理.docx和.doc文件", variable=self.filetype_var,
                        value="both").pack(side=tk.LEFT, padx=5)

        # 进度和统计信息
        progress_frame = ttk.LabelFrame(self.tab_main, text="处理进度", padding=10)
        progress_frame.pack(fill=tk.X, padx=10, pady=5)

        # 进度条
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(progress_frame, variable=self.progress_var, maximum=100)
        self.progress_bar.pack(fill=tk.X, pady=5)

        # 统计信息
        stats_frame = ttk.Frame(progress_frame)
        stats_frame.pack(fill=tk.X, pady=5)

        self.total_label = ttk.Label(stats_frame, text="总文件: 0")
        self.total_label.pack(side=tk.LEFT, padx=20)

        self.processed_label = ttk.Label(stats_frame, text="已处理: 0")
        self.processed_label.pack(side=tk.LEFT, padx=20)

        self.modified_label = ttk.Label(stats_frame, text="已修改: 0")
        self.modified_label.pack(side=tk.LEFT, padx=20)

        self.errors_label = ttk.Label(stats_frame, text="错误: 0")
        self.errors_label.pack(side=tk.LEFT, padx=20)

        self.skipped_label = ttk.Label(stats_frame, text="跳过.doc: 0")
        self.skipped_label.pack(side=tk.LEFT, padx=20)

        # 控制按钮框架
        button_frame = ttk.Frame(self.tab_main)
        button_frame.pack(fill=tk.X, padx=10, pady=10)

        # 创建按钮并保存引用
        self.start_button = ttk.Button(button_frame, text="开始处理",
                                       command=self.start_processing)
        self.start_button.pack(side=tk.LEFT, padx=5)

        self.stop_button = ttk.Button(button_frame, text="停止",
                                      command=self.stop_processing,
                                      state=tk.DISABLED)
        self.stop_button.pack(side=tk.LEFT, padx=5)

        ttk.Button(button_frame, text="测试查找", command=self.test_find).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="清空日志", command=self.clear_log).pack(side=tk.LEFT, padx=5)

        # 初始化统计
        self.reset_stats()

    def setup_advanced_tab(self):
        # 正则表达式设置
        regex_frame = ttk.LabelFrame(self.tab_advanced, text="正则表达式设置", padding=10)
        regex_frame.pack(fill=tk.X, padx=10, pady=5)

        self.use_regex_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(regex_frame, text="使用正则表达式", variable=self.use_regex_var,
                        command=self.toggle_regex).pack(anchor=tk.W, pady=2)

        self.regex_pattern = tk.StringVar(value=r"每周处理故障\d+个")
        ttk.Label(regex_frame, text="正则表达式:").pack(anchor=tk.W, pady=(10, 2))
        ttk.Entry(regex_frame, textvariable=self.regex_pattern, width=50).pack(fill=tk.X, pady=2)

        self.case_sensitive_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(regex_frame, text="区分大小写", variable=self.case_sensitive_var).pack(anchor=tk.W, pady=2)

        # 示例
        ttk.Label(regex_frame, text="示例:", font=("Arial", 9, "bold")).pack(anchor=tk.W, pady=(10, 2))
        examples = [
            r"\d+个 - 匹配任意数量的数字",
            r"故障[0-9]+个 - 匹配'故障'后跟数字",
            r"第[一二三四五六七八九十]+周 - 匹配中文周数",
        ]
        for example in examples:
            ttk.Label(regex_frame, text=f"  {example}", font=("Arial", 8)).pack(anchor=tk.W, pady=1)

        # 处理范围设置
        scope_frame = ttk.LabelFrame(self.tab_advanced, text="处理范围", padding=10)
        scope_frame.pack(fill=tk.X, padx=10, pady=5)

        self.process_headers_var = tk.BooleanVar(value=True)
        self.process_footers_var = tk.BooleanVar(value=True)
        self.process_tables_var = tk.BooleanVar(value=True)

        ttk.Checkbutton(scope_frame, text="处理页眉", variable=self.process_headers_var).grid(
            row=0, column=0, sticky=tk.W, padx=5, pady=2)
        ttk.Checkbutton(scope_frame, text="处理页脚", variable=self.process_footers_var).grid(
            row=0, column=1, sticky=tk.W, padx=5, pady=2)
        ttk.Checkbutton(scope_frame, text="处理表格", variable=self.process_tables_var).grid(
            row=0, column=2, sticky=tk.W, padx=5, pady=2)

        # 备份设置
        backup_frame = ttk.LabelFrame(self.tab_advanced, text="备份设置", padding=10)
        backup_frame.pack(fill=tk.X, padx=10, pady=5)

        ttk.Label(backup_frame, text="备份文件夹命名格式:").pack(anchor=tk.W, pady=2)

        self.backup_format_var = tk.StringVar(value="backup_%Y%m%d_%H%M%S")
        ttk.Entry(backup_frame, textvariable=self.backup_format_var, width=40).pack(anchor=tk.W, pady=2)

        ttk.Label(backup_frame, text="示例: backup_%Y%m%d_%H%M%S -> backup_20231201_143025",
                  font=("Arial", 8)).pack(anchor=tk.W, pady=2)

        # 高级按钮
        button_frame = ttk.Frame(self.tab_advanced)
        button_frame.pack(fill=tk.X, padx=10, pady=10)

        ttk.Button(button_frame, text="验证正则表达式", command=self.validate_regex).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="批量重命名备份", command=self.rename_backups).pack(side=tk.LEFT, padx=5)

    def setup_log_tab(self):
        # 日志文本框
        log_frame = ttk.Frame(self.tab_log)
        log_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # 日志文本框
        self.log_text = scrolledtext.ScrolledText(
            log_frame,
            wrap=tk.WORD,
            width=80,
            height=30,
            font=("Consolas", 9)
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)

        # 日志控制按钮
        log_buttons_frame = ttk.Frame(self.tab_log)
        log_buttons_frame.pack(fill=tk.X, padx=10, pady=(0, 10))

        ttk.Button(log_buttons_frame, text="保存日志", command=self.save_log).pack(side=tk.LEFT, padx=5)
        ttk.Button(log_buttons_frame, text="清空日志", command=self.clear_log).pack(side=tk.LEFT, padx=5)
        ttk.Button(log_buttons_frame, text="复制到剪贴板", command=self.copy_log).pack(side=tk.LEFT, padx=5)

        # 日志级别筛选
        ttk.Label(log_buttons_frame, text="日志级别:").pack(side=tk.LEFT, padx=(20, 5))
        self.log_level_var = tk.StringVar(value="ALL")
        log_levels = ["ALL", "INFO", "WARNING", "ERROR"]
        level_menu = ttk.OptionMenu(log_buttons_frame, self.log_level_var, "ALL",
                                    *log_levels, command=lambda _=None: self.render_log())
        level_menu.pack(side=tk.LEFT, padx=5)

    def setup_help_tab(self):
        # 帮助文本
        help_text = """
        Word文档批量处理器 - 使用说明

        1. 基本使用
        ------------
        a. 选择包含Word文档的文件夹
        b. 输入要查找和替换的文本
        c. 设置处理选项
        d. 点击"开始处理"按钮

        2. 功能说明
        ------------
        • 创建备份: 在处理前自动创建文件备份
        • 包含子文件夹: 递归处理子文件夹中的文档
        • 保留文本格式: 替换时保留原有的字体、颜色等格式
        • 支持.docx和.doc格式文件

        3. 高级功能
        ------------
        • 正则表达式: 支持使用正则表达式进行复杂匹配
        • 处理范围: 可以选择是否处理页眉、页脚、表格
        • 备份设置: 自定义备份文件夹命名格式

        4. 注意事项
        ------------
        • 处理前请确保文件没有被其他程序打开
        • 建议先在小批量文件上测试
        • 处理过程中不要关闭程序

        5. 正则表达式示例
        ------------
        • \\\\d+个 - 匹配任意数量的数字
        • 故障[0-9]+个 - 匹配'故障'后跟数字
        • 第[一二三四五六七八九十]+周 - 匹配中文周数

        版本: {version}
        开发者: Word文档批量处理器团队
        """.replace("{version}", APP_VERSION)

        help_frame = ttk.Frame(self.tab_help)
        help_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        help_text_widget = scrolledtext.ScrolledText(
            help_frame,
            wrap=tk.WORD,
            width=80,
            height=30,
            font=("微软雅黑", 10)
        )
        help_text_widget.pack(fill=tk.BOTH, expand=True)
        help_text_widget.insert(tk.END, help_text)
        help_text_widget.config(state=tk.DISABLED)  # 设置为只读

    def setup_status_bar(self):
        # 状态栏
        self.status_bar = ttk.Frame(self.root, relief=tk.SUNKEN)
        self.status_bar.pack(side=tk.BOTTOM, fill=tk.X)

        self.status_label = ttk.Label(self.status_bar, text="就绪")
        self.status_label.pack(side=tk.LEFT, padx=10, pady=2)

        self.time_label = ttk.Label(self.status_bar, text="")
        self.time_label.pack(side=tk.RIGHT, padx=10, pady=2)

        # 更新时间显示
        self.update_time()

    def update_time(self):
        current_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.time_label.config(text=f"时间: {current_time}")
        self.root.after(1000, self.update_time)

    def browse_folder(self):
        folder_selected = filedialog.askdirectory(title="选择包含Word文档的文件夹")
        if folder_selected:
            self.folder_path.set(folder_selected)
            self.log_message(f"选择文件夹: {folder_selected}", "INFO")

    def toggle_regex(self):
        if self.use_regex_var.get():
            self.find_text.set(self.regex_pattern.get())

    def validate_regex(self):
        pattern = self.regex_pattern.get()
        try:
            re.compile(pattern)
            messagebox.showinfo("正则表达式验证", f"正则表达式 '{pattern}' 语法正确")
        except re.error as e:
            messagebox.showerror("正则表达式错误", f"正则表达式错误:\n{str(e)}")

    def rename_backups(self):
        messagebox.showinfo("功能提示", "批量重命名备份功能将在后续版本中实现")

    def log_message(self, message, level="INFO"):
        """将消息添加到日志队列（可在任意线程调用）"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        log_entry = f"[{timestamp}] [{level}] {message}"
        self.log_queue.put((level, log_entry))

    def level_visible(self, level):
        """当前日志级别下拉框是否显示该级别"""
        selected = self.log_level_var.get()
        return selected == "ALL" or selected == level

    def check_queue(self):
        """检查并处理日志队列中的消息"""
        try:
            while True:
                level, message = self.log_queue.get_nowait()
                self.log_records.append((level, message))
                if self.level_visible(level):
                    self.log_text.insert(tk.END, message + "\n")
                    self.log_text.see(tk.END)  # 滚动到底部
        except queue.Empty:
            pass
        finally:
            self.root.after(100, self.check_queue)

    def render_log(self):
        """按当前级别筛选重新渲染日志框"""
        self.log_text.delete("1.0", tk.END)
        for level, message in self.log_records:
            if self.level_visible(level):
                self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)

    def save_log(self):
        file_path = filedialog.asksaveasfilename(
            defaultextension=".txt",
            filetypes=[("Text files", "*.txt"), ("All files", "*.*")]
        )
        if file_path:
            try:
                # 保存完整日志（不受界面上的级别筛选影响）
                with open(file_path, "w", encoding="utf-8") as f:
                    for _level, message in self.log_records:
                        f.write(message + "\n")
                self.log_message(f"日志已保存到: {file_path}", "INFO")
            except Exception as e:
                messagebox.showerror("保存错误", f"无法保存日志: {str(e)}")

    def clear_log(self):
        self.log_records.clear()
        self.log_text.delete("1.0", tk.END)
        self.log_message("日志已清空", "INFO")

    def copy_log(self):
        self.root.clipboard_clear()
        self.root.clipboard_append(self.log_text.get("1.0", tk.END))
        self.log_message("日志已复制到剪贴板", "INFO")

    def reset_stats(self):
        self.stats = {
            "total": 0,
            "processed": 0,
            "modified": 0,
            "errors": 0,
            "skipped": 0
        }
        self.update_stats_display()

    def update_stats_display(self):
        self.total_label.config(text=f"总文件: {self.stats['total']}")
        self.processed_label.config(text=f"已处理: {self.stats['processed']}")
        self.modified_label.config(text=f"已修改: {self.stats['modified']}")
        self.errors_label.config(text=f"错误: {self.stats['errors']}")
        self.skipped_label.config(text=f"跳过.doc: {self.stats['skipped']}")

    def start_processing(self):
        folder = self.folder_path.get()
        if not folder or not os.path.exists(folder):
            messagebox.showerror("错误", "请选择有效的文件夹路径")
            return

        # 查找内容必须非空：空字符串会匹配到每个位置，等于把整篇文档拆散
        find_text = self.regex_pattern.get() if self.use_regex_var.get() else self.find_text.get()
        if not find_text:
            messagebox.showerror(
                "错误",
                "「查找内容」不能为空。\n\n"
                "空内容会被当成“处处都匹配”，结果是把替换内容插进每一段文字里，"
                "整批文档都会被破坏。请先填写要查找的文字。"
            )
            return

        if self.use_regex_var.get():
            try:
                re.compile(find_text)
            except re.error as e:
                messagebox.showerror("正则表达式错误", f"「高级设置」中的正则表达式无法编译：\n{e}\n\n"
                                                       f"修正后再开始处理。")
                return

        # 禁用开始按钮，启用停止按钮
        self.start_button.config(state=tk.DISABLED)
        self.stop_button.config(state=tk.NORMAL)
        self.stop_processing_requested = False
        self.stopped_by_user = False

        # 重置统计
        self.reset_stats()

        # 开始处理线程
        self.processing_thread = threading.Thread(target=self.process_documents_thread)
        self.processing_thread.daemon = True
        self.processing_thread.start()

    def stop_processing(self):
        self.stop_processing_requested = True
        self.log_message("用户请求停止处理", "WARNING")
        self.status_label.config(text="正在停止...")

    def current_extensions(self):
        """当前勾选的文件类型"""
        return ('.docx', '.doc') if self.filetype_var.get() == "both" else ('.docx',)

    def is_skipped_dir(self, root_path, backup_dir):
        """备份目录与以 backup_ 开头的目录一律不扫描，避免把备份再处理一遍"""
        if backup_dir:
            try:
                if os.path.normcase(os.path.abspath(root_path)) == \
                        os.path.normcase(os.path.abspath(backup_dir)):
                    return True
            except Exception:
                pass
        return os.path.basename(root_path).lower().startswith("backup_")

    def collect_files(self, folder, recursive, backup_dir=None):
        """收集待处理的 Word 文档，跳过 Word 的 ~$ 临时锁定文件"""
        extensions = self.current_extensions()
        file_list = []

        def accept(name):
            return name.lower().endswith(extensions) and not name.startswith("~$")

        if recursive:
            for root, dirs, files in os.walk(folder):
                if self.is_skipped_dir(root, backup_dir):
                    dirs[:] = []
                    continue
                for file in files:
                    if accept(file):
                        file_list.append(os.path.join(root, file))
        else:
            for file in os.listdir(folder):
                full = os.path.join(folder, file)
                if os.path.isfile(full) and accept(file):
                    file_list.append(full)
        return file_list

    def test_find(self):
        folder = self.folder_path.get()
        if not folder or not os.path.exists(folder):
            messagebox.showerror("错误", "请选择有效的文件夹路径")
            return

        find_text = self.regex_pattern.get() if self.use_regex_var.get() else self.find_text.get()
        if not find_text:
            messagebox.showerror("错误", "请输入要查找的内容")
            return

        self.log_message(f"开始测试查找: '{find_text}'", "INFO")

        # 在单独的线程中运行测试
        thread = threading.Thread(target=self.test_find_thread, args=(folder, find_text))
        thread.daemon = True
        thread.start()

    def test_find_thread(self, folder, find_text):
        """只读扫描：不改任何文件，用于在正式处理前确认能命中多少份文档"""
        try:
            file_list = self.collect_files(folder, self.recursive_var.get())
            self.log_message(f"测试查找范围: {len(file_list)} 个文件"
                             f"（{'含子文件夹' if self.recursive_var.get() else '仅当前文件夹'}）", "INFO")

            found_files = []
            unreadable = 0
            for file_path in file_list:
                try:
                    doc = Document(file_path)

                    hit = False
                    for paragraph in iter_doc_paragraphs(
                            doc,
                            tables=self.process_tables_var.get(),
                            headers=self.process_headers_var.get(),
                            footers=self.process_footers_var.get()):
                        if self.check_text_match(paragraph.text, find_text, self.use_regex_var.get(),
                                                 self.case_sensitive_var.get()):
                            hit = True
                            break

                    if hit:
                        found_files.append(file_path)
                        self.log_message(f"找到: {os.path.relpath(file_path, folder)}", "INFO")
                except Exception:
                    # .doc 等无法用 python-docx 打开的文件，这里静默跳过（正式处理时会单独提示）
                    unreadable += 1

            self.log_message(f"测试完成，找到 {len(found_files)} 个包含目标文本的文件"
                             + (f"，{unreadable} 个文件无法读取（.doc 或已损坏）" if unreadable else ""), "INFO")

            if found_files:
                # 在新窗口中显示结果
                self.root.after(0, self.show_find_results, found_files)

        except Exception as e:
            self.log_message(f"测试查找时出错: {str(e)}", "ERROR")

    def show_find_results(self, files):
        result_window = tk.Toplevel(self.root)
        result_window.title("查找结果")
        result_window.geometry("600x400")

        ttk.Label(result_window, text=f"找到 {len(files)} 个文件包含目标文本:",
                  font=("Arial", 10, "bold")).pack(pady=10)

        # 使用Treeview显示更好的列表
        tree_frame = ttk.Frame(result_window)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # 创建Treeview
        tree = ttk.Treeview(tree_frame, columns=("序号", "文件名", "路径"), show="headings", height=15)

        # 设置列
        tree.heading("序号", text="序号")
        tree.heading("文件名", text="文件名")
        tree.heading("路径", text="路径")

        tree.column("序号", width=50, anchor="center")
        tree.column("文件名", width=150)
        tree.column("路径", width=350)

        # 添加滚动条
        scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)

        # 添加数据
        for i, file in enumerate(files, 1):
            tree.insert("", tk.END, values=(i, os.path.basename(file), os.path.dirname(file)))

        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        ttk.Button(result_window, text="关闭", command=result_window.destroy).pack(pady=10)

    def process_documents_thread(self):
        try:
            folder = self.folder_path.get()
            old_text = self.find_text.get()
            new_text = self.replace_text.get()

            if self.use_regex_var.get():
                old_text = self.regex_pattern.get()

            if not old_text:
                self.log_message("查找内容为空，已终止处理（空内容会破坏整批文档）", "ERROR")
                self.root.after(0, self.processing_complete)
                return

            # 先建备份文件夹，再把它的子树排除在扫描之外
            backup_dir = None
            if self.backup_var.get():
                backup_format = self.backup_format_var.get()
                try:
                    backup_dir_name = datetime.now().strftime(backup_format) if "%" in backup_format else backup_format
                except ValueError as e:
                    self.log_message(f"备份文件夹命名格式无效: {e}（请检查 % 后面的字母）", "ERROR")
                    self.root.after(0, self.processing_complete)
                    return
                if not backup_dir_name.strip():
                    backup_dir_name = "backup_" + datetime.now().strftime("%Y%m%d_%H%M%S")
                backup_dir = os.path.join(folder, backup_dir_name)
                try:
                    os.makedirs(backup_dir, exist_ok=True)
                    self.log_message(f"备份文件夹: {backup_dir}", "INFO")
                except Exception as e:
                    self.log_message(f"无法创建备份文件夹（{e}），为安全起见已终止处理", "ERROR")
                    self.root.after(0, self.processing_complete)
                    return

            # 获取文件列表
            file_list = self.collect_files(folder, self.recursive_var.get(), backup_dir)

            self.stats["total"] = len(file_list)
            self.root.after(0, self.update_stats_display)

            if not file_list:
                self.log_message("未找到符合条件的Word文档", "WARNING")
                self.root.after(0, self.processing_complete)
                return

            self.log_message(f"开始处理 {len(file_list)} 个文件"
                             f"（{'含子文件夹' if self.recursive_var.get() else '仅当前文件夹'}）", "INFO")

            # 处理每个文件
            for i, file_path in enumerate(file_list):
                if self.stop_processing_requested:
                    self.stopped_by_user = True
                    self.log_message("处理已停止", "WARNING")
                    break

                self.stats["processed"] = i + 1
                progress = (i + 1) / len(file_list) * 100

                self.root.after(0, lambda p=progress: self.progress_var.set(p))
                self.root.after(0, self.update_stats_display)

                try:
                    # 处理文件
                    modified = self.process_single_file(
                        file_path, old_text, new_text, backup_dir,
                        self.use_regex_var.get(), self.case_sensitive_var.get(),
                        base_folder=folder
                    )

                    if modified:
                        self.stats["modified"] += 1
                        self.log_message(f"✓ 已修改: {os.path.basename(file_path)}", "INFO")
                    else:
                        self.log_message(f"- 未修改: {os.path.basename(file_path)}", "INFO")

                except Exception as e:
                    self.stats["errors"] += 1
                    self.log_message(f"✗ 错误: {os.path.basename(file_path)} - {str(e)}", "ERROR")

            # 处理完成
            self.root.after(0, self.update_stats_display)
            self.log_message(f"处理完成! 总计: {self.stats['total']}, "
                             f"修改: {self.stats['modified']}, 错误: {self.stats['errors']}"
                             + (f", 跳过 .doc: {self.stats['skipped']}" if self.stats['skipped'] else ""), "INFO")

            self.root.after(0, self.processing_complete)

        except Exception as e:
            self.log_message(f"处理过程中出现错误: {str(e)}", "ERROR")
            self.root.after(0, self.processing_complete)

    def process_single_file(self, file_path, old_text, new_text, backup_dir=None,
                            use_regex=False, case_sensitive=False, base_folder=None):
        """处理单个文件；返回 True 表示文档确实被改动并保存"""
        # 检查文件是否存在
        if not os.path.exists(file_path):
            return False

        # 检查文件是否有效（非空）
        if os.path.getsize(file_path) == 0:
            return False

        # 先尝试打开：打不开的（旧版 .doc）直接跳过，不必浪费备份空间
        try:
            doc = Document(file_path)
        except Exception as e:
            if file_path.lower().endswith('.doc'):
                self.stats["skipped"] += 1
                self.log_message(f"跳过旧版 .doc（需先在 Word 里另存为 .docx）: "
                                 f"{os.path.basename(file_path)}", "WARNING")
                return False
            raise e

        # 创建备份：失败就跳过这个文件，绝不“没备份也照改”
        if backup_dir:
            try:
                if base_folder:
                    rel_path = os.path.relpath(file_path, base_folder)
                else:
                    rel_path = os.path.basename(file_path)
                if rel_path.startswith(".."):
                    rel_path = os.path.basename(file_path)
                # 保留子文件夹层级，不同目录下的同名文件不会互相覆盖
                backup_path = os.path.join(backup_dir, rel_path)
                parent_dir = os.path.dirname(backup_path)
                if parent_dir:
                    os.makedirs(parent_dir, exist_ok=True)
                shutil.copy2(file_path, backup_path)
            except Exception as e:
                raise RuntimeError(f"备份失败，已跳过该文件（{e}）")

        modified = False

        # 正文、表格、页眉、页脚统一按段落处理
        for paragraph in iter_doc_paragraphs(
                doc,
                tables=self.process_tables_var.get(),
                headers=self.process_headers_var.get(),
                footers=self.process_footers_var.get()):
            if self.replace_in_paragraph(paragraph, old_text, new_text, use_regex, case_sensitive):
                modified = True

        # 保存修改
        if modified:
            doc.save(file_path)

        return modified

    def check_text_match(self, text, pattern, use_regex=False, case_sensitive=False):
        """检查文本是否匹配"""
        if not text or not pattern:
            return False

        if use_regex:
            flags = 0 if case_sensitive else re.IGNORECASE
            try:
                return bool(re.search(pattern, text, flags))
            except:
                return False
        else:
            if case_sensitive:
                return pattern in text
            else:
                return pattern.lower() in text.lower()

    @staticmethod
    def find_spans(text, old_text, use_regex=False, case_sensitive=False):
        """返回 text 中所有匹配片段的 (起, 止) 位置；一处不漏"""
        if not text or not old_text:
            return []

        spans = []
        if use_regex:
            flags = 0 if case_sensitive else re.IGNORECASE
            try:
                for match in re.finditer(old_text, text, flags):
                    spans.append((match.start(), match.end()))
            except re.error:
                return []
            return spans

        if case_sensitive:
            cursor = 0
            while True:
                idx = text.find(old_text, cursor)
                if idx < 0:
                    break
                spans.append((idx, idx + len(old_text)))
                cursor = idx + len(old_text)
            return spans

        haystack = text.lower()
        needle = old_text.lower()
        cursor = 0
        while True:
            idx = haystack.find(needle, cursor)
            if idx < 0:
                break
            spans.append((idx, idx + len(needle)))
            cursor = idx + len(needle)
        return spans

    @staticmethod
    def locate_run(bounds, position):
        """找出拼接文本中第 position 个字符属于第几个 run"""
        for i, (start, end) in enumerate(bounds):
            if start <= position < end:
                return i
        return len(bounds) - 1 if bounds else None

    def replace_in_paragraph(self, paragraph, old_text, new_text, use_regex=False, case_sensitive=False):
        """替换一个段落里的目标文本，返回是否真的改动"""
        if not old_text:
            # 空内容会匹配到每个位置，等于把段落拆散，必须挡住
            return False

        if self.preserve_format_var.get():
            return self.replace_across_runs(paragraph, old_text, new_text, use_regex, case_sensitive)
        return self.replace_whole_paragraph(paragraph, old_text, new_text, use_regex, case_sensitive)

    def replace_across_runs(self, paragraph, old_text, new_text, use_regex=False, case_sensitive=False):
        """保留格式的替换：允许目标文字被 Word 拆在多个 run 里"""
        runs = list(paragraph.runs)
        if not runs:
            return False

        full_text = "".join(run.text for run in runs)
        spans = self.find_spans(full_text, old_text, use_regex, case_sensitive)
        if not spans:
            return False

        # 每个 run 在拼接文本中占据的区间
        bounds = []
        cursor = 0
        for run in runs:
            length = len(run.text)
            bounds.append((cursor, cursor + length))
            cursor += length

        new_texts = [run.text for run in runs]

        # 从后往前改，前面匹配的位置才不会被打乱
        for start, end in reversed(spans):
            start_idx = self.locate_run(bounds, start)
            if start_idx is None:
                continue
            if end == start:
                end_idx = start_idx
            else:
                end_idx = self.locate_run(bounds, end - 1)
                if end_idx is None:
                    end_idx = start_idx

            local_start = min(start - bounds[start_idx][0], len(new_texts[start_idx]))

            if end_idx == start_idx:
                local_end = min(end - bounds[start_idx][0], len(new_texts[start_idx]))
                new_texts[start_idx] = (new_texts[start_idx][:local_start] + new_text
                                        + new_texts[start_idx][local_end:])
            else:
                new_texts[start_idx] = new_texts[start_idx][:local_start] + new_text
                for k in range(start_idx + 1, end_idx):
                    new_texts[k] = ""
                local_end = max(0, end - bounds[end_idx][0])
                new_texts[end_idx] = new_texts[end_idx][local_end:]

        changed = False
        for run, text in zip(runs, new_texts):
            if run.text != text:
                run.text = text
                changed = True
        return changed

    def replace_whole_paragraph(self, paragraph, old_text, new_text, use_regex=False, case_sensitive=False):
        """不保留格式的替换：整段统一用第一个 run 的格式，替换最彻底"""
        runs = list(paragraph.runs)
        if not runs:
            return False

        full_text = "".join(run.text for run in runs)
        if not full_text:
            return False

        if use_regex:
            flags = 0 if case_sensitive else re.IGNORECASE
            try:
                if not re.search(old_text, full_text, flags):
                    return False
                replaced = re.sub(old_text, new_text, full_text, flags=flags)
            except re.error:
                return False
        else:
            spans = self.find_spans(full_text, old_text, False, case_sensitive)
            if not spans:
                return False
            pieces = []
            cursor = 0
            for start, end in spans:
                pieces.append(full_text[cursor:start])
                pieces.append(new_text)
                cursor = end
            pieces.append(full_text[cursor:])
            replaced = "".join(pieces)

        if replaced == full_text:
            return False

        runs[0].text = replaced
        for run in runs[1:]:
            run.text = ""
        return True

    def processing_complete(self):
        """处理完成后的清理工作"""
        # 恢复按钮状态
        self.start_button.config(state=tk.NORMAL)
        self.stop_button.config(state=tk.DISABLED)

        stopped = self.stopped_by_user
        self.status_label.config(text="已停止" if stopped else "处理完成")
        if not stopped:
            self.progress_var.set(100)

        summary = (f"总计文件: {self.stats['total']}\n"
                   f"成功修改: {self.stats['modified']}\n"
                   f"处理错误: {self.stats['errors']}")
        if self.stats["skipped"]:
            summary += (f"\n跳过 .doc: {self.stats['skipped']}"
                        f"\n（.doc 是旧版二进制格式，请在 Word 里另存为 .docx 再处理）")

        title = "已停止" if stopped else "处理完成"
        head = "处理已中途停止，已处理的文件不会回滚。" if stopped else "文档处理完成！"

        # 显示完成对话框
        self.root.after(100, lambda: messagebox.showinfo(title, f"{head}\n\n{summary}"))


# 主程序入口
if __name__ == "__main__":
    root = tk.Tk()

    # 设置主题（如果可用）
    try:
        import sv_ttk

        sv_ttk.set_theme("dark")  # 或 "light"
        print("使用sv_ttk主题")
    except ImportError:
        print("未安装sv_ttk，使用默认主题")
        # 设置一些基本的样式
        style = ttk.Style()
        style.theme_use('clam')

    # 设置窗口图标（ico 已随 exe 一起打包，取打包后的真实路径）
    try:
        root.iconbitmap(resource_path("word_icon.ico"))
    except Exception:
        pass

    app = WordBatchProcessorGUI(root)
    root.mainloop()