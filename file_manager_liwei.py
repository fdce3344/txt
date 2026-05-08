#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
文件管理工具 - 完整版
作者：李伟
功能：
1. 跨文件夹复制/移动文件（支持按扩展名过滤）
2. 统计电子表格（Excel + ET）并导出到Excel
3. 统计 WPS/Word 文档并导出到Excel
4. 打包/加密文件夹或文件为ZIP（支持密码，默认以源文件名命名）
5. 电子表格拆分合并：按指定字段拆分，合并多个Excel文件
6. 美化电子表格：首行加粗着色、冻结首行、自动调整列宽
7. 批量文件重命名：查找并替换文件名中的指定字符（支持递归子文件夹）
"""

import os
import shutil
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from pathlib import Path
from collections import Counter
from datetime import datetime

# ---------- 依赖检查和导入 ----------
try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

try:
    import pandas as pd
    PANDAS_AVAILABLE = True
except ImportError:
    PANDAS_AVAILABLE = False

try:
    import pyzipper
    PYZIPPER_AVAILABLE = True
except ImportError:
    PYZIPPER_AVAILABLE = False

# ==================== 核心功能函数 ====================

def collect_files(src_folders, extensions=None):
    """递归收集文件"""
    files = []
    for folder in src_folders:
        folder_path = Path(folder).resolve()
        if not folder_path.is_dir():
            continue
        for root, dirs, filenames in os.walk(folder_path):
            for name in filenames:
                file_path = Path(root) / name
                if extensions is None or file_path.suffix.lower() in extensions:
                    files.append(file_path)
    return files

def copy_or_move_files(src_files, dest_folder, action='copy', progress_callback=None):
    """复制或移动文件"""
    dest_path = Path(dest_folder).resolve()
    dest_path.mkdir(parents=True, exist_ok=True)
    total = len(src_files)
    success = 0
    failed = 0
    for i, src in enumerate(src_files):
        try:
            dest_file = dest_path / src.name
            if action == 'copy':
                shutil.copy2(src, dest_file)
            else:
                shutil.move(str(src), str(dest_file))
            success += 1
        except Exception as e:
            failed += 1
            if progress_callback:
                progress_callback(i+1, total, f"失败: {src.name} - {e}")
        if progress_callback:
            progress_callback(i+1, total, f"已处理: {src.name}")
    return success, failed

def count_spreadsheets(folder):
    """统计电子表格（Excel + ET）"""
    spreadsheet_ext = {'.xls', '.xlsx', '.xlsm', '.xlsb', '.et'}
    folder_path = Path(folder).resolve()
    if not folder_path.is_dir():
        return []
    result = []
    for root, dirs, files in os.walk(folder_path):
        for name in files:
            file_path = Path(root) / name
            if file_path.suffix.lower() in spreadsheet_ext:
                result.append(file_path)
    return result

def count_wps_doc(folder):
    """统计 .wps 和 .doc/.docx"""
    folder_path = Path(folder).resolve()
    if not folder_path.is_dir():
        return [], []
    wps_files = []
    doc_files = []
    for root, dirs, files in os.walk(folder_path):
        for name in files:
            file_path = Path(root) / name
            ext = file_path.suffix.lower()
            if ext == '.wps':
                wps_files.append(file_path)
            elif ext in ('.doc', '.docx'):
                doc_files.append(file_path)
    return wps_files, doc_files

def export_stats_to_excel(spreadsheet_files, wps_files, doc_files, output_path):
    """导出统计结果到Excel"""
    wb = Workbook()
    default_sheet = wb.active
    wb.remove(default_sheet)

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center")

    ws1 = wb.create_sheet("电子表格统计")
    ws1.append(["序号", "文件名", "完整路径"])
    for col in range(1, 4):
        cell = ws1.cell(row=1, column=col)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
    for idx, f in enumerate(spreadsheet_files, 1):
        ws1.append([idx, f.name, str(f)])
    ws1.column_dimensions['B'].width = 40
    ws1.column_dimensions['C'].width = 60

    ws2 = wb.create_sheet("WPS文件统计")
    ws2.append(["序号", "文件名", "完整路径"])
    for col in range(1, 4):
        cell = ws2.cell(row=1, column=col)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
    for idx, f in enumerate(wps_files, 1):
        ws2.append([idx, f.name, str(f)])
    ws2.column_dimensions['B'].width = 40
    ws2.column_dimensions['C'].width = 60

    ws3 = wb.create_sheet("Word文档统计")
    ws3.append(["序号", "文件名", "完整路径"])
    for col in range(1, 4):
        cell = ws3.cell(row=1, column=col)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
    for idx, f in enumerate(doc_files, 1):
        ws3.append([idx, f.name, str(f)])
    ws3.column_dimensions['B'].width = 40
    ws3.column_dimensions['C'].width = 60

    ws4 = wb.create_sheet("汇总")
    ws4.append(["项目", "数量"])
    ws4.cell(row=1, column=1).font = header_font
    ws4.cell(row=1, column=1).fill = header_fill
    ws4.cell(row=1, column=2).font = header_font
    ws4.cell(row=1, column=2).fill = header_fill
    ws4.append(["电子表格总数", len(spreadsheet_files)])
    ws4.append(["WPS文件总数", len(wps_files)])
    ws4.append(["Word文档总数", len(doc_files)])
    ws4.append(["统计时间", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    ws4.column_dimensions['A'].width = 20
    ws4.column_dimensions['B'].width = 15

    wb.save(output_path)

def zip_files_or_folders(source_paths, output_zip, password=None):
    """打包并加密ZIP"""
    if not PYZIPPER_AVAILABLE:
        raise ImportError("请安装 pyzipper: pip install pyzipper")
    with pyzipper.AESZipFile(output_zip, 'w', compression=pyzipper.ZIP_DEFLATED, encryption=pyzipper.WZ_AES if password else None) as zf:
        if password:
            zf.setpassword(password.encode('utf-8'))
        for src_path in source_paths:
            src = Path(src_path)
            if not src.exists():
                continue
            if src.is_file():
                zf.write(src, arcname=src.name)
            else:
                for root, dirs, files in os.walk(src):
                    for file in files:
                        full_path = Path(root) / file
                        arcname = str(full_path.relative_to(src.parent))
                        zf.write(full_path, arcname=arcname)

def split_by_column(excel_path, sheet_name, column_name, output_mode, output_path):
    """按字段拆分Excel"""
    if not PANDAS_AVAILABLE:
        raise ImportError("需要安装pandas: pip install pandas")
    df = pd.read_excel(excel_path, sheet_name=sheet_name)
    if column_name not in df.columns:
        raise ValueError(f"列 '{column_name}' 不存在于工作表中")
    unique_values = df[column_name].dropna().unique()
    if output_mode == 'sheet':
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            for val in unique_values:
                subset = df[df[column_name] == val]
                sheet_name_val = str(val)[:31]
                subset.to_excel(writer, sheet_name=sheet_name_val, index=False)
    else:
        output_dir = Path(output_path)
        output_dir.mkdir(parents=True, exist_ok=True)
        for val in unique_values:
            subset = df[df[column_name] == val]
            safe_name = str(val).replace('/', '_').replace('\\', '_').replace(':', '_')[:50]
            out_file = output_dir / f"{safe_name}.xlsx"
            subset.to_excel(out_file, index=False)

def merge_excel_files(file_list, merge_mode, output_path):
    """合并多个Excel文件"""
    if not PANDAS_AVAILABLE:
        raise ImportError("需要安装pandas: pip install pandas")
    if merge_mode == 'rows':
        df_list = []
        for f in file_list:
            df = pd.read_excel(f, sheet_name=0)
            df_list.append(df)
        merged_df = pd.concat(df_list, ignore_index=True)
        merged_df.to_excel(output_path, index=False)
    else:
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            for f in file_list:
                sheet_name = Path(f).stem[:31]
                df = pd.read_excel(f, sheet_name=0)
                df.to_excel(writer, sheet_name=sheet_name, index=False)

def beautify_excel(file_path, sheet_name=None, auto_width=True, header_bg_color="4F81BD"):
    """美化Excel表格：首行加粗着色、冻结首行、自动调整列宽"""
    if not OPENPYXL_AVAILABLE:
        raise ImportError("需要安装openpyxl: pip install openpyxl")
    wb = load_workbook(file_path)
    if sheet_name is None:
        ws = wb.active
    else:
        ws = wb[sheet_name]
    
    # 首行样式
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color=header_bg_color, end_color=header_bg_color, fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center")
    for col in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=col)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
    
    # 冻结首行
    ws.freeze_panes = 'A2'
    
    # 自动调整列宽
    if auto_width:
        for col in range(1, ws.max_column + 1):
            max_length = 0
            col_letter = get_column_letter(col)
            for row in range(1, ws.max_row + 1):
                cell_value = ws.cell(row=row, column=col).value
                if cell_value:
                    try:
                        max_length = max(max_length, len(str(cell_value)))
                    except:
                        pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[col_letter].width = adjusted_width
    
    wb.save(file_path)

def batch_rename_files(folder_path, search_text, replace_text, include_subfolders=False, preview=False):
    """
    批量重命名文件（支持递归子文件夹）
    folder_path: 目标文件夹路径
    search_text: 要查找的字符
    replace_text: 替换后的字符
    include_subfolders: 是否包含子文件夹
    preview: 是否仅预览（True返回变更列表，False执行重命名）
    返回: (changes_list, renamed_count)
    """
    folder = Path(folder_path)
    if not folder.exists():
        raise FileNotFoundError(f"文件夹不存在: {folder_path}")
    
    changes = []
    renamed_count = 0
    
    # 确定要遍历的路径
    if include_subfolders:
        # 递归遍历所有子文件夹
        iterator = folder.rglob('*')
    else:
        # 仅遍历当前文件夹
        iterator = folder.iterdir()
    
    for item in iterator:
        if item.is_file():
            old_name = item.name
            new_name = old_name.replace(search_text, replace_text)
            
            if new_name != old_name:
                new_path = item.parent / new_name
                if preview:
                    # 显示相对路径，便于理解
                    rel_path = item.relative_to(folder)
                    changes.append((str(rel_path), new_name))
                else:
                    # 检查目标文件是否已存在
                    if new_path.exists():
                        raise FileExistsError(f"目标文件已存在: {new_path}")
                    item.rename(new_path)
                    renamed_count += 1
                    rel_path = item.relative_to(folder) if include_subfolders else item.name
                    changes.append((str(rel_path), new_name))
    
    if preview:
        return changes, len(changes)
    else:
        return changes, renamed_count

# ==================== GUI 应用程序 ====================

class UltimateFileManager:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("📦 文件管理工具 - 作者：李伟")
        self.root.geometry("1000x800")
        self.root.minsize(900, 700)
        self.root.configure(bg="#f5f5f5")

        self.setup_styles()

        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)

        self.notebook = ttk.Notebook(main_frame)
        self.notebook.pack(fill=tk.BOTH, expand=True)

        # 创建七个选项卡
        self.tab_copy = ttk.Frame(self.notebook)
        self.tab_spread = ttk.Frame(self.notebook)
        self.tab_wps = ttk.Frame(self.notebook)
        self.tab_zip = ttk.Frame(self.notebook)
        self.tab_excel = ttk.Frame(self.notebook)
        self.tab_beauty = ttk.Frame(self.notebook)
        self.tab_rename = ttk.Frame(self.notebook)

        self.notebook.add(self.tab_copy, text="✂️ 复制/移动文件")
        self.notebook.add(self.tab_spread, text="📊 统计电子表格")
        self.notebook.add(self.tab_wps, text="📄 统计WPS/Word")
        self.notebook.add(self.tab_zip, text="🗜️ 打包加密")
        self.notebook.add(self.tab_excel, text="📑 表格拆分合并")
        self.notebook.add(self.tab_beauty, text="🎨 美化表格")
        self.notebook.add(self.tab_rename, text="✏️ 批量重命名")

        # 构建各个页面
        self.build_copy_move_tab()
        self.build_spreadsheet_tab()
        self.build_wps_doc_tab()
        self.build_zip_tab()
        self.build_excel_tab()
        self.build_beauty_tab()
        self.build_rename_tab()

        # 状态栏
        self.status_var = tk.StringVar(value="就绪 | 作者：李伟")
        status_bar = ttk.Label(self.root, textvariable=self.status_var, relief=tk.SUNKEN, anchor=tk.W, padding=(5,2))
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)

        # 关于菜单
        self.create_menu()

    def create_menu(self):
        menubar = tk.Menu(self.root)
        about_menu = tk.Menu(menubar, tearoff=0)
        about_menu.add_command(label="关于", command=self.show_about)
        menubar.add_cascade(label="帮助", menu=about_menu)
        self.root.config(menu=menubar)

    def show_about(self):
        messagebox.showinfo("关于", "文件管理工具\n版本：6.0\n作者：李伟\n\n功能：\n- 文件复制/移动\n- 统计电子表格、WPS/Word文档\n- 打包加密ZIP\n- 拆分合并Excel\n- 美化表格（首行加粗着色、冻结窗格）\n- 批量文件重命名（支持子文件夹）")

    def setup_styles(self):
        style = ttk.Style()
        style.theme_use('clam')
        style.configure("TNotebook.Tab", padding=[12, 4], font=('微软雅黑', 10))
        style.map("TNotebook.Tab", background=[("selected", "#e1e1e1")])
        style.configure("Accent.TButton", foreground="white", background="#0078d7")
        style.map("Accent.TButton",
                  background=[('active', '#005a9e'), ('pressed', '#004c8c')])
        style.configure("TLabelframe", relief=tk.GROOVE, borderwidth=2)
        style.configure("TLabelframe.Label", font=('微软雅黑', 9, 'bold'))
        style.configure("TLabel", background="#f5f5f5", font=('微软雅黑', 9))

    # ------------------ 页面1：复制/移动 ------------------
    def build_copy_move_tab(self):
        src_frame = ttk.LabelFrame(self.tab_copy, text="📂 源文件夹", padding=8)
        src_frame.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)

        list_container = ttk.Frame(src_frame)
        list_container.pack(fill=tk.BOTH, expand=True)

        self.src_listbox = tk.Listbox(list_container, height=6, font=('Consolas', 9), bg='white', selectbackground="#0078d7")
        scrollbar = ttk.Scrollbar(list_container, orient=tk.VERTICAL, command=self.src_listbox.yview)
        self.src_listbox.configure(yscrollcommand=scrollbar.set)
        self.src_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        btn_frame = ttk.Frame(list_container)
        btn_frame.pack(side=tk.RIGHT, padx=8)
        ttk.Button(btn_frame, text="➕ 添加文件夹", command=self.add_source_folder, width=14).pack(pady=3)
        ttk.Button(btn_frame, text="➖ 移除选中", command=self.remove_source_folder, width=14).pack(pady=3)

        dest_frame = ttk.LabelFrame(self.tab_copy, text="🎯 目标文件夹", padding=8)
        dest_frame.pack(fill=tk.X, padx=8, pady=8)

        self.dest_var = tk.StringVar()
        dest_entry = ttk.Entry(dest_frame, textvariable=self.dest_var, font=('Consolas', 9))
        dest_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(dest_frame, text="📁 浏览", command=self.select_dest_folder, width=10).pack(side=tk.RIGHT, padx=5)

        opt_frame = ttk.LabelFrame(self.tab_copy, text="⚙️ 操作选项", padding=8)
        opt_frame.pack(fill=tk.X, padx=8, pady=8)

        self.action_var = tk.StringVar(value="copy")
        ttk.Radiobutton(opt_frame, text="📋 复制 (保留原文件)", variable=self.action_var, value="copy").pack(side=tk.LEFT, padx=15)
        ttk.Radiobutton(opt_frame, text="✂️ 移动 (原文件将被剪切)", variable=self.action_var, value="move").pack(side=tk.LEFT, padx=15)

        filter_frame = ttk.Frame(opt_frame)
        filter_frame.pack(side=tk.RIGHT, padx=10)
        self.filter_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(filter_frame, text="🔍 按扩展名过滤", variable=self.filter_var,
                        command=self.toggle_filter_entry).pack(side=tk.LEFT)
        self.ext_entry = ttk.Entry(filter_frame, width=18, state=tk.DISABLED)
        self.ext_entry.pack(side=tk.LEFT, padx=5)
        ttk.Label(filter_frame, text="(如 .txt,.pdf)").pack(side=tk.LEFT)

        exec_btn = ttk.Button(self.tab_copy, text="🚀 开始执行", command=self.start_copy_move, style="Accent.TButton")
        exec_btn.pack(pady=12)

        log_frame = ttk.LabelFrame(self.tab_copy, text="📋 执行日志", padding=5)
        log_frame.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)
        self.log_text = scrolledtext.ScrolledText(log_frame, height=12, wrap=tk.WORD, font=('Consolas', 9), bg='#ffffff')
        self.log_text.pack(fill=tk.BOTH, expand=True)

    def add_source_folder(self):
        folder = filedialog.askdirectory(title="选择源文件夹")
        if folder:
            self.src_listbox.insert(tk.END, folder)

    def remove_source_folder(self):
        selected = self.src_listbox.curselection()
        if selected:
            self.src_listbox.delete(selected)

    def select_dest_folder(self):
        folder = filedialog.askdirectory(title="选择目标文件夹")
        if folder:
            self.dest_var.set(folder)

    def toggle_filter_entry(self):
        self.ext_entry.config(state=tk.NORMAL if self.filter_var.get() else tk.DISABLED)

    def start_copy_move(self):
        src_folders = list(self.src_listbox.get(0, tk.END))
        if not src_folders:
            messagebox.showerror("错误", "请至少添加一个源文件夹")
            return
        dest_folder = self.dest_var.get().strip()
        if not dest_folder:
            messagebox.showerror("错误", "请选择目标文件夹")
            return
        extensions = None
        if self.filter_var.get():
            ext_str = self.ext_entry.get().strip()
            if ext_str:
                extensions = []
                for ext in ext_str.split(','):
                    ext = ext.strip().lower()
                    if not ext.startswith('.'):
                        ext = '.' + ext
                    extensions.append(ext)
        action = self.action_var.get()
        self.log_text.delete(1.0, tk.END)
        self.status_var.set("正在收集文件...")
        self.log_text.insert(tk.END, "🔄 正在收集文件，请稍候...\n")
        self.root.update_idletasks()

        def task():
            try:
                files = collect_files(src_folders, extensions)
                if not files:
                    self.root.after(0, lambda: messagebox.showinfo("提示", "未找到任何符合条件的文件"))
                    self.root.after(0, lambda: self.status_var.set("就绪 | 作者：李伟"))
                    return
                total = len(files)
                self.root.after(0, lambda: self.log_text.insert(tk.END, f"✅ 共找到 {total} 个文件，开始处理...\n"))
                self.root.after(0, lambda: self.status_var.set(f"处理中 (0/{total})"))
                def progress_callback(current, total, msg):
                    self.root.after(0, lambda: self.log_text.insert(tk.END, msg + "\n"))
                    self.root.after(0, lambda: self.log_text.see(tk.END))
                    self.root.after(0, lambda: self.status_var.set(f"处理中 ({current}/{total}) | 作者：李伟"))
                success, failed = copy_or_move_files(files, dest_folder, action, progress_callback)
                self.root.after(0, lambda: self.log_text.insert(tk.END, f"\n🎉 完成！成功: {success}, 失败: {failed}\n"))
                self.root.after(0, lambda: self.status_var.set(f"完成: 成功 {success}, 失败 {failed} | 作者：李伟"))
            except Exception as e:
                self.root.after(0, lambda: self.log_text.insert(tk.END, f"❌ 错误: {str(e)}\n"))
                self.root.after(0, lambda: self.status_var.set("执行出错 | 作者：李伟"))
        threading.Thread(target=task, daemon=True).start()

    # ------------------ 页面2：统计电子表格 ------------------
    def build_spreadsheet_tab(self):
        folder_frame = ttk.Frame(self.tab_spread)
        folder_frame.pack(fill=tk.X, padx=10, pady=12)
        self.ss_folder_var = tk.StringVar()
        ttk.Entry(folder_frame, textvariable=self.ss_folder_var, font=('Consolas', 9)).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(folder_frame, text="📁 浏览", command=self.select_ss_folder).pack(side=tk.RIGHT, padx=5)
        btn_frame = ttk.Frame(self.tab_spread)
        btn_frame.pack(pady=8)
        ttk.Button(btn_frame, text="🔍 开始统计", command=self.start_spreadsheet_count, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="📎 导出到Excel", command=self.export_spreadsheet_to_excel, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        result_frame = ttk.LabelFrame(self.tab_spread, text="📈 统计结果", padding=8)
        result_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        self.ss_result_text = scrolledtext.ScrolledText(result_frame, wrap=tk.WORD, font=('Consolas', 9), bg='#ffffff')
        self.ss_result_text.pack(fill=tk.BOTH, expand=True)
        self.last_spreadsheet_files = []

    def select_ss_folder(self):
        folder = filedialog.askdirectory(title="选择要统计的文件夹")
        if folder:
            self.ss_folder_var.set(folder)

    def start_spreadsheet_count(self):
        folder = self.ss_folder_var.get().strip()
        if not folder:
            messagebox.showerror("错误", "请选择文件夹")
            return
        self.ss_result_text.delete(1.0, tk.END)
        self.status_var.set("正在统计...")
        self.root.update_idletasks()
        def task():
            try:
                files = count_spreadsheets(folder)
                self.last_spreadsheet_files = files
                if not files:
                    result = "📭 未找到电子表格文件。"
                else:
                    name_counter = Counter(f.name for f in files)
                    result = f"✅ 共找到 {len(files)} 个电子表格文件：\n\n"
                    for idx, f in enumerate(files, 1):
                        result += f"{idx:3d}. {f.name}\n"
                    result += f"\n📊 总计: {len(files)} 个\n"
                    result += "\n📌 同名文件统计：\n"
                    for name, cnt in name_counter.items():
                        if cnt > 1:
                            result += f"   {name} : {cnt} 个\n"
                self.root.after(0, lambda: self.ss_result_text.insert(1.0, result))
                self.root.after(0, lambda: self.status_var.set("统计完成 | 作者：李伟"))
            except Exception as e:
                self.root.after(0, lambda: self.ss_result_text.insert(1.0, f"❌ 错误: {str(e)}"))
                self.root.after(0, lambda: self.status_var.set("统计出错 | 作者：李伟"))
        threading.Thread(target=task, daemon=True).start()

    def export_spreadsheet_to_excel(self):
        if not OPENPYXL_AVAILABLE:
            messagebox.showerror("缺少依赖", "请先安装 openpyxl: pip install openpyxl")
            return
        folder = self.ss_folder_var.get().strip()
        if not folder:
            messagebox.showerror("错误", "请先选择要统计的文件夹")
            return
        spreadsheet_files = count_spreadsheets(folder)
        wps_files, doc_files = count_wps_doc(folder)
        if not spreadsheet_files and not wps_files and not doc_files:
            messagebox.showinfo("无数据", "该文件夹下没有电子表格、WPS或Word文档。")
            return
        output_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel文件", "*.xlsx")])
        if output_path:
            try:
                export_stats_to_excel(spreadsheet_files, wps_files, doc_files, output_path)
                messagebox.showinfo("导出成功", f"已导出到:\n{output_path}")
            except Exception as e:
                messagebox.showerror("导出失败", str(e))

    # ------------------ 页面3：统计WPS/Word ------------------
    def build_wps_doc_tab(self):
        folder_frame = ttk.Frame(self.tab_wps)
        folder_frame.pack(fill=tk.X, padx=10, pady=12)
        self.wd_folder_var = tk.StringVar()
        ttk.Entry(folder_frame, textvariable=self.wd_folder_var, font=('Consolas', 9)).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(folder_frame, text="📁 浏览", command=self.select_wd_folder).pack(side=tk.RIGHT, padx=5)
        btn_frame = ttk.Frame(self.tab_wps)
        btn_frame.pack(pady=8)
        ttk.Button(btn_frame, text="🔍 开始统计", command=self.start_wps_doc_count, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="📎 导出到Excel", command=self.export_wps_to_excel, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        result_frame = ttk.LabelFrame(self.tab_wps, text="📌 统计结果", padding=8)
        result_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        self.wd_result_text = scrolledtext.ScrolledText(result_frame, wrap=tk.WORD, font=('Consolas', 9), bg='#ffffff')
        self.wd_result_text.pack(fill=tk.BOTH, expand=True)
        self.last_wps_files = []
        self.last_doc_files = []

    def select_wd_folder(self):
        folder = filedialog.askdirectory(title="选择要统计的文件夹")
        if folder:
            self.wd_folder_var.set(folder)

    def start_wps_doc_count(self):
        folder = self.wd_folder_var.get().strip()
        if not folder:
            messagebox.showerror("错误", "请选择文件夹")
            return
        self.wd_result_text.delete(1.0, tk.END)
        self.status_var.set("正在统计...")
        self.root.update_idletasks()
        def task():
            try:
                wps_list, doc_list = count_wps_doc(folder)
                self.last_wps_files = wps_list
                self.last_doc_files = doc_list
                result = ""
                result += f"📄 【.wps 文件】共 {len(wps_list)} 个：\n"
                for idx, f in enumerate(wps_list, 1):
                    result += f"  {idx:3d}. {f.name}\n"
                result += f"\n📝 【.doc/.docx 文件】共 {len(doc_list)} 个：\n"
                for idx, f in enumerate(doc_list, 1):
                    result += f"  {idx:3d}. {f.name}\n"
                result += f"\n📊 总计：.wps {len(wps_list)} 个，.doc/.docx {len(doc_list)} 个"
                if not wps_list and not doc_list:
                    result = "📭 未找到 .wps 或 .doc/.docx 文件。"
                self.root.after(0, lambda: self.wd_result_text.insert(1.0, result))
                self.root.after(0, lambda: self.status_var.set("统计完成 | 作者：李伟"))
            except Exception as e:
                self.root.after(0, lambda: self.wd_result_text.insert(1.0, f"❌ 错误: {str(e)}"))
                self.root.after(0, lambda: self.status_var.set("统计出错 | 作者：李伟"))
        threading.Thread(target=task, daemon=True).start()

    def export_wps_to_excel(self):
        if not OPENPYXL_AVAILABLE:
            messagebox.showerror("缺少依赖", "请先安装 openpyxl: pip install openpyxl")
            return
        folder = self.wd_folder_var.get().strip()
        if not folder:
            messagebox.showerror("错误", "请先选择要统计的文件夹")
            return
        spreadsheet_files = count_spreadsheets(folder)
        wps_files, doc_files = count_wps_doc(folder)
        if not spreadsheet_files and not wps_files and not doc_files:
            messagebox.showinfo("无数据", "该文件夹下没有电子表格、WPS或Word文档。")
            return
        output_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel文件", "*.xlsx")])
        if output_path:
            try:
                export_stats_to_excel(spreadsheet_files, wps_files, doc_files, output_path)
                messagebox.showinfo("导出成功", f"已导出到:\n{output_path}")
            except Exception as e:
                messagebox.showerror("导出失败", str(e))

    # ------------------ 页面4：打包加密 ------------------
    def build_zip_tab(self):
        src_frame = ttk.LabelFrame(self.tab_zip, text="📦 要打包的项目（文件或文件夹）", padding=8)
        src_frame.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)
        list_container = ttk.Frame(src_frame)
        list_container.pack(fill=tk.BOTH, expand=True)
        self.zip_src_listbox = tk.Listbox(list_container, height=6, font=('Consolas', 9), bg='white', selectbackground="#0078d7")
        scrollbar = ttk.Scrollbar(list_container, orient=tk.VERTICAL, command=self.zip_src_listbox.yview)
        self.zip_src_listbox.configure(yscrollcommand=scrollbar.set)
        self.zip_src_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        btn_frame = ttk.Frame(list_container)
        btn_frame.pack(side=tk.RIGHT, padx=8)
        ttk.Button(btn_frame, text="➕ 添加文件", command=self.add_zip_file, width=14).pack(pady=3)
        ttk.Button(btn_frame, text="📁 添加文件夹", command=self.add_zip_folder, width=14).pack(pady=3)
        ttk.Button(btn_frame, text="➖ 移除选中", command=self.remove_zip_item, width=14).pack(pady=3)
        
        output_frame = ttk.LabelFrame(self.tab_zip, text="🗜️ 输出设置", padding=8)
        output_frame.pack(fill=tk.X, padx=8, pady=8)
        ttk.Label(output_frame, text="输出ZIP路径:").grid(row=0, column=0, sticky=tk.W, padx=5, pady=5)
        self.zip_output_var = tk.StringVar()
        self.zip_output_entry = ttk.Entry(output_frame, textvariable=self.zip_output_var, font=('Consolas', 9), width=50)
        self.zip_output_entry.grid(row=0, column=1, padx=5, pady=5)
        ttk.Button(output_frame, text="浏览...", command=self.select_zip_output).grid(row=0, column=2, padx=5)
        ttk.Button(output_frame, text="📝 默认名称", command=self.set_default_zip_name).grid(row=0, column=3, padx=5)
        
        ttk.Label(output_frame, text="加密密码（可选）:").grid(row=1, column=0, sticky=tk.W, padx=5, pady=5)
        self.zip_password_var = tk.StringVar()
        self.zip_password_entry = ttk.Entry(output_frame, textvariable=self.zip_password_var, show="*", width=30)
        self.zip_password_entry.grid(row=1, column=1, sticky=tk.W, padx=5, pady=5)
        self.show_pwd_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(output_frame, text="显示密码", variable=self.show_pwd_var, command=self.toggle_password_visibility).grid(row=1, column=2, sticky=tk.W, padx=5)
        
        exec_btn = ttk.Button(self.tab_zip, text="🔒 开始打包", command=self.start_zip, style="Accent.TButton")
        exec_btn.pack(pady=12)
        
        log_frame = ttk.LabelFrame(self.tab_zip, text="📋 打包日志", padding=5)
        log_frame.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)
        self.zip_log_text = scrolledtext.ScrolledText(log_frame, height=12, wrap=tk.WORD, font=('Consolas', 9), bg='#ffffff')
        self.zip_log_text.pack(fill=tk.BOTH, expand=True)

    def add_zip_file(self):
        files = filedialog.askopenfilenames(title="选择要打包的文件")
        for f in files:
            self.zip_src_listbox.insert(tk.END, f)
        self.set_default_zip_name()

    def add_zip_folder(self):
        folder = filedialog.askdirectory(title="选择要打包的文件夹")
        if folder:
            self.zip_src_listbox.insert(tk.END, folder)
        self.set_default_zip_name()

    def remove_zip_item(self):
        selected = self.zip_src_listbox.curselection()
        if selected:
            self.zip_src_listbox.delete(selected)
        self.set_default_zip_name()

    def set_default_zip_name(self):
        """根据第一个项目名称设置默认输出文件名"""
        items = list(self.zip_src_listbox.get(0, tk.END))
        if items:
            first_item = Path(items[0])
            base_name = first_item.stem if first_item.is_file() else first_item.name
            default_path = Path(first_item.parent) / f"{base_name}.zip"
            self.zip_output_var.set(str(default_path))
        else:
            self.zip_output_var.set("")

    def select_zip_output(self):
        file_path = filedialog.asksaveasfilename(defaultextension=".zip", filetypes=[("ZIP压缩文件", "*.zip")])
        if file_path:
            self.zip_output_var.set(file_path)

    def toggle_password_visibility(self):
        if self.show_pwd_var.get():
            self.zip_password_entry.config(show="")
        else:
            self.zip_password_entry.config(show="*")

    def start_zip(self):
        src_paths = list(self.zip_src_listbox.get(0, tk.END))
        if not src_paths:
            messagebox.showerror("错误", "请至少添加一个文件或文件夹")
            return
        output_zip = self.zip_output_var.get().strip()
        if not output_zip:
            messagebox.showerror("错误", "请指定输出ZIP文件路径")
            return
        password = self.zip_password_var.get().strip()
        if password and not PYZIPPER_AVAILABLE:
            messagebox.showerror("缺少依赖", "加密需要 pyzipper 库，请执行: pip install pyzipper")
            return
        if not PYZIPPER_AVAILABLE:
            reply = messagebox.askyesno("无加密库", "未安装 pyzipper，将使用无加密的ZIP打包。是否继续？")
            if not reply:
                return
        self.zip_log_text.delete(1.0, tk.END)
        self.status_var.set("正在打包...")
        self.zip_log_text.insert(tk.END, "🔄 正在创建ZIP文件，请稍候...\n")
        self.root.update_idletasks()
        def task():
            try:
                if PYZIPPER_AVAILABLE and password:
                    zip_func = zip_files_or_folders
                else:
                    import zipfile
                    def standard_zip(src_paths, output_zip, password=None):
                        with zipfile.ZipFile(output_zip, 'w', zipfile.ZIP_DEFLATED) as zf:
                            for src in src_paths:
                                src_path = Path(src)
                                if src_path.is_file():
                                    zf.write(src_path, arcname=src_path.name)
                                else:
                                    for root, dirs, files in os.walk(src_path):
                                        for file in files:
                                            full_path = Path(root) / file
                                            arcname = str(full_path.relative_to(src_path.parent))
                                            zf.write(full_path, arcname=arcname)
                    zip_func = standard_zip
                zip_func(src_paths, output_zip, password if PYZIPPER_AVAILABLE and password else None)
                self.root.after(0, lambda: self.zip_log_text.insert(tk.END, f"✅ 打包成功！\n输出文件: {output_zip}\n"))
                self.root.after(0, lambda: self.status_var.set("打包完成 | 作者：李伟"))
                if password and not PYZIPPER_AVAILABLE:
                    self.root.after(0, lambda: messagebox.showwarning("未加密", "由于缺少pyzipper，ZIP文件未加密。"))
            except Exception as e:
                self.root.after(0, lambda: self.zip_log_text.insert(tk.END, f"❌ 打包失败: {str(e)}\n"))
                self.root.after(0, lambda: self.status_var.set("打包出错 | 作者：李伟"))
        threading.Thread(target=task, daemon=True).start()

    # ------------------ 页面5：表格拆分合并 ------------------
    def build_excel_tab(self):
        inner_nb = ttk.Notebook(self.tab_excel)
        inner_nb.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        split_frame = ttk.Frame(inner_nb)
        inner_nb.add(split_frame, text="✂️ 按字段拆分")
        self.build_split_tab(split_frame)

        merge_frame = ttk.Frame(inner_nb)
        inner_nb.add(merge_frame, text="🔗 合并Excel文件")
        self.build_merge_tab(merge_frame)

    def build_split_tab(self, parent):
        file_frame = ttk.LabelFrame(parent, text="源文件", padding=5)
        file_frame.pack(fill=tk.X, padx=8, pady=5)
        self.split_file_var = tk.StringVar()
        ttk.Entry(file_frame, textvariable=self.split_file_var, font=('Consolas', 9)).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(file_frame, text="浏览...", command=self.select_split_file).pack(side=tk.RIGHT, padx=5)

        sheet_frame = ttk.LabelFrame(parent, text="工作表", padding=5)
        sheet_frame.pack(fill=tk.X, padx=8, pady=5)
        self.split_sheet_var = tk.StringVar()
        self.split_sheet_combo = ttk.Combobox(sheet_frame, textvariable=self.split_sheet_var, state='readonly', width=50)
        self.split_sheet_combo.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(sheet_frame, text="加载工作表", command=self.load_split_sheets).pack(side=tk.RIGHT, padx=5)

        col_frame = ttk.LabelFrame(parent, text="拆分字段（列名）", padding=5)
        col_frame.pack(fill=tk.X, padx=8, pady=5)
        self.split_col_var = tk.StringVar()
        self.split_col_combo = ttk.Combobox(col_frame, textvariable=self.split_col_var, state='readonly', width=50)
        self.split_col_combo.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(col_frame, text="加载列名", command=self.load_split_columns).pack(side=tk.RIGHT, padx=5)

        mode_frame = ttk.LabelFrame(parent, text="输出模式", padding=5)
        mode_frame.pack(fill=tk.X, padx=8, pady=5)
        self.split_mode_var = tk.StringVar(value="sheet")
        ttk.Radiobutton(mode_frame, text="拆分到同一个文件的不同工作表", variable=self.split_mode_var, value="sheet").pack(anchor=tk.W, padx=10, pady=2)
        ttk.Radiobutton(mode_frame, text="拆分为独立的Excel文件（每个值一个文件）", variable=self.split_mode_var, value="file").pack(anchor=tk.W, padx=10, pady=2)

        out_frame = ttk.LabelFrame(parent, text="输出", padding=5)
        out_frame.pack(fill=tk.X, padx=8, pady=5)
        self.split_output_var = tk.StringVar()
        ttk.Entry(out_frame, textvariable=self.split_output_var, font=('Consolas', 9)).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(out_frame, text="浏览...", command=self.select_split_output).pack(side=tk.RIGHT, padx=5)
        ttk.Label(out_frame, text="（工作表模式选文件路径，文件模式选文件夹）", foreground="gray").pack(anchor=tk.W)

        ttk.Button(parent, text="🚀 开始拆分", command=self.start_split, style="Accent.TButton").pack(pady=10)
        log_frame = ttk.LabelFrame(parent, text="拆分日志", padding=5)
        log_frame.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)
        self.split_log_text = scrolledtext.ScrolledText(log_frame, height=10, wrap=tk.WORD, font=('Consolas', 9), bg='#ffffff')
        self.split_log_text.pack(fill=tk.BOTH, expand=True)

    def build_merge_tab(self, parent):
        list_frame = ttk.LabelFrame(parent, text="要合并的Excel文件列表", padding=5)
        list_frame.pack(fill=tk.BOTH, expand=True, padx=8, pady=5)
        self.merge_listbox = tk.Listbox(list_frame, height=6, font=('Consolas', 9), bg='white', selectbackground="#0078d7")
        scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.merge_listbox.yview)
        self.merge_listbox.configure(yscrollcommand=scrollbar.set)
        self.merge_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        btn_frame = ttk.Frame(list_frame)
        btn_frame.pack(side=tk.RIGHT, padx=8)
        ttk.Button(btn_frame, text="➕ 添加文件", command=self.add_merge_file, width=14).pack(pady=3)
        ttk.Button(btn_frame, text="➖ 移除选中", command=self.remove_merge_file, width=14).pack(pady=3)
        ttk.Button(btn_frame, text="🗑️ 清空全部", command=self.clear_merge_files, width=14).pack(pady=3)

        mode_frame = ttk.LabelFrame(parent, text="合并模式", padding=5)
        mode_frame.pack(fill=tk.X, padx=8, pady=5)
        self.merge_mode_var = tk.StringVar(value="rows")
        ttk.Radiobutton(mode_frame, text="按行合并（所有文件追加到第一个工作表）", variable=self.merge_mode_var, value="rows").pack(anchor=tk.W, padx=10, pady=2)
        ttk.Radiobutton(mode_frame, text="按工作表合并（每个文件作为单独工作表）", variable=self.merge_mode_var, value="sheets").pack(anchor=tk.W, padx=10, pady=2)

        out_frame = ttk.LabelFrame(parent, text="输出文件", padding=5)
        out_frame.pack(fill=tk.X, padx=8, pady=5)
        self.merge_output_var = tk.StringVar()
        ttk.Entry(out_frame, textvariable=self.merge_output_var, font=('Consolas', 9)).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(out_frame, text="浏览...", command=self.select_merge_output).pack(side=tk.RIGHT, padx=5)

        ttk.Button(parent, text="🔗 开始合并", command=self.start_merge, style="Accent.TButton").pack(pady=10)
        log_frame = ttk.LabelFrame(parent, text="合并日志", padding=5)
        log_frame.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)
        self.merge_log_text = scrolledtext.ScrolledText(log_frame, height=10, wrap=tk.WORD, font=('Consolas', 9), bg='#ffffff')
        self.merge_log_text.pack(fill=tk.BOTH, expand=True)

    def select_split_file(self):
        file_path = filedialog.askopenfilename(filetypes=[("Excel文件", "*.xlsx *.xlsm"), ("所有文件", "*.*")])
        if file_path:
            self.split_file_var.set(file_path)
            self.split_sheet_var.set('')
            self.split_col_var.set('')
            self.split_sheet_combo['values'] = []
            self.split_col_combo['values'] = []

    def load_split_sheets(self):
        file_path = self.split_file_var.get().strip()
        if not file_path or not os.path.exists(file_path):
            messagebox.showerror("错误", "请先选择有效的Excel文件")
            return
        try:
            xl = pd.ExcelFile(file_path)
            sheets = xl.sheet_names
            self.split_sheet_combo['values'] = sheets
            if sheets:
                self.split_sheet_var.set(sheets[0])
            else:
                self.split_sheet_var.set('')
        except Exception as e:
            messagebox.showerror("加载失败", f"无法读取工作表：{str(e)}")

    def load_split_columns(self):
        file_path = self.split_file_var.get().strip()
        sheet_name = self.split_sheet_var.get().strip()
        if not file_path or not sheet_name:
            messagebox.showerror("错误", "请先选择文件和加载工作表")
            return
        try:
            df = pd.read_excel(file_path, sheet_name=sheet_name, nrows=0)
            cols = df.columns.tolist()
            self.split_col_combo['values'] = cols
            if cols:
                self.split_col_var.set(cols[0])
            else:
                self.split_col_var.set('')
        except Exception as e:
            messagebox.showerror("加载失败", f"无法读取列名：{str(e)}")

    def select_split_output(self):
        mode = self.split_mode_var.get()
        if mode == 'sheet':
            path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel文件", "*.xlsx")])
        else:
            path = filedialog.askdirectory(title="选择输出文件夹")
        if path:
            self.split_output_var.set(path)

    def start_split(self):
        file_path = self.split_file_var.get().strip()
        sheet_name = self.split_sheet_var.get().strip()
        col_name = self.split_col_var.get().strip()
        output_mode = self.split_mode_var.get()
        output_path = self.split_output_var.get().strip()
        if not all([file_path, sheet_name, col_name, output_path]):
            messagebox.showerror("错误", "请填写所有必要参数")
            return
        if not PANDAS_AVAILABLE:
            messagebox.showerror("缺少依赖", "拆分功能需要 pandas，请执行: pip install pandas")
            return
        self.split_log_text.delete(1.0, tk.END)
        self.status_var.set("正在拆分...")
        self.split_log_text.insert(tk.END, "🔄 正在拆分，请稍候...\n")
        self.root.update_idletasks()
        def task():
            try:
                split_by_column(file_path, sheet_name, col_name, output_mode, output_path)
                self.root.after(0, lambda: self.split_log_text.insert(tk.END, "✅ 拆分完成！\n"))
                self.root.after(0, lambda: self.status_var.set("拆分完成 | 作者：李伟"))
            except Exception as e:
                self.root.after(0, lambda: self.split_log_text.insert(tk.END, f"❌ 拆分失败: {str(e)}\n"))
                self.root.after(0, lambda: self.status_var.set("拆分出错 | 作者：李伟"))
        threading.Thread(target=task, daemon=True).start()

    def add_merge_file(self):
        files = filedialog.askopenfilenames(filetypes=[("Excel文件", "*.xlsx *.xlsm"), ("所有文件", "*.*")])
        for f in files:
            self.merge_listbox.insert(tk.END, f)

    def remove_merge_file(self):
        selected = self.merge_listbox.curselection()
        if selected:
            self.merge_listbox.delete(selected)

    def clear_merge_files(self):
        self.merge_listbox.delete(0, tk.END)

    def select_merge_output(self):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel文件", "*.xlsx")])
        if path:
            self.merge_output_var.set(path)

    def start_merge(self):
        file_list = list(self.merge_listbox.get(0, tk.END))
        if len(file_list) < 2:
            messagebox.showerror("错误", "请至少添加两个Excel文件进行合并")
            return
        output_path = self.merge_output_var.get().strip()
        if not output_path:
            messagebox.showerror("错误", "请指定输出文件路径")
            return
        merge_mode = self.merge_mode_var.get()
        if not PANDAS_AVAILABLE:
            messagebox.showerror("缺少依赖", "合并功能需要 pandas，请执行: pip install pandas")
            return
        self.merge_log_text.delete(1.0, tk.END)
        self.status_var.set("正在合并...")
        self.merge_log_text.insert(tk.END, "🔄 正在合并，请稍候...\n")
        self.root.update_idletasks()
        def task():
            try:
                merge_excel_files(file_list, merge_mode, output_path)
                self.root.after(0, lambda: self.merge_log_text.insert(tk.END, "✅ 合并完成！\n"))
                self.root.after(0, lambda: self.status_var.set("合并完成 | 作者：李伟"))
            except Exception as e:
                self.root.after(0, lambda: self.merge_log_text.insert(tk.END, f"❌ 合并失败: {str(e)}\n"))
                self.root.after(0, lambda: self.status_var.set("合并出错 | 作者：李伟"))
        threading.Thread(target=task, daemon=True).start()

    # ------------------ 页面6：美化表格 ------------------
    def build_beauty_tab(self):
        file_frame = ttk.LabelFrame(self.tab_beauty, text="Excel文件", padding=5)
        file_frame.pack(fill=tk.X, padx=8, pady=5)
        self.beauty_file_var = tk.StringVar()
        ttk.Entry(file_frame, textvariable=self.beauty_file_var, font=('Consolas', 9)).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(file_frame, text="浏览...", command=self.select_beauty_file).pack(side=tk.RIGHT, padx=5)

        sheet_frame = ttk.LabelFrame(self.tab_beauty, text="工作表（留空则处理当前活动工作表）", padding=5)
        sheet_frame.pack(fill=tk.X, padx=8, pady=5)
        self.beauty_sheet_var = tk.StringVar()
        ttk.Entry(sheet_frame, textvariable=self.beauty_sheet_var, font=('Consolas', 9)).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(sheet_frame, text="加载工作表列表", command=self.load_beauty_sheets).pack(side=tk.RIGHT, padx=5)
        self.beauty_sheet_combo = ttk.Combobox(sheet_frame, textvariable=self.beauty_sheet_var, state='readonly', width=30)
        self.beauty_sheet_combo.pack(side=tk.LEFT, padx=5)

        opt_frame = ttk.LabelFrame(self.tab_beauty, text="美化选项", padding=5)
        opt_frame.pack(fill=tk.X, padx=8, pady=5)
        self.auto_width_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(opt_frame, text="自动调整列宽", variable=self.auto_width_var).pack(anchor=tk.W, padx=10)
        color_frame = ttk.Frame(opt_frame)
        color_frame.pack(anchor=tk.W, padx=10, pady=5)
        ttk.Label(color_frame, text="首行背景色（十六进制）:").pack(side=tk.LEFT)
        self.header_color_var = tk.StringVar(value="4F81BD")
        ttk.Entry(color_frame, textvariable=self.header_color_var, width=10).pack(side=tk.LEFT, padx=5)
        ttk.Label(color_frame, text="例如: 4F81BD (蓝) 或 92D050 (绿)").pack(side=tk.LEFT)

        ttk.Button(self.tab_beauty, text="🎨 开始美化", command=self.start_beautify, style="Accent.TButton").pack(pady=10)

        log_frame = ttk.LabelFrame(self.tab_beauty, text="美化日志", padding=5)
        log_frame.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)
        self.beauty_log_text = scrolledtext.ScrolledText(log_frame, height=10, wrap=tk.WORD, font=('Consolas', 9), bg='#ffffff')
        self.beauty_log_text.pack(fill=tk.BOTH, expand=True)

    def select_beauty_file(self):
        file_path = filedialog.askopenfilename(filetypes=[("Excel文件", "*.xlsx *.xlsm"), ("所有文件", "*.*")])
        if file_path:
            self.beauty_file_var.set(file_path)
            self.beauty_sheet_var.set('')
            self.beauty_sheet_combo['values'] = []

    def load_beauty_sheets(self):
        file_path = self.beauty_file_var.get().strip()
        if not file_path or not os.path.exists(file_path):
            messagebox.showerror("错误", "请先选择有效的Excel文件")
            return
        try:
            wb = load_workbook(file_path, read_only=True)
            sheets = wb.sheetnames
            self.beauty_sheet_combo['values'] = sheets
            if sheets:
                self.beauty_sheet_var.set(sheets[0])
            else:
                self.beauty_sheet_var.set('')
            wb.close()
        except Exception as e:
            messagebox.showerror("加载失败", f"无法读取工作表：{str(e)}")

    def start_beautify(self):
        file_path = self.beauty_file_var.get().strip()
        if not file_path or not os.path.exists(file_path):
            messagebox.showerror("错误", "请先选择Excel文件")
            return
        sheet_name = self.beauty_sheet_var.get().strip()
        if sheet_name == "":
            sheet_name = None
        auto_width = self.auto_width_var.get()
        header_color = self.header_color_var.get().strip()
        if not OPENPYXL_AVAILABLE:
            messagebox.showerror("缺少依赖", "美化功能需要 openpyxl，请执行: pip install openpyxl")
            return
        self.beauty_log_text.delete(1.0, tk.END)
        self.status_var.set("正在美化...")
        self.beauty_log_text.insert(tk.END, "🔄 正在美化表格，请稍候...\n")
        self.root.update_idletasks()
        def task():
            try:
                beautify_excel(file_path, sheet_name, auto_width, header_color)
                self.root.after(0, lambda: self.beauty_log_text.insert(tk.END, "✅ 美化完成！\n"))
                self.root.after(0, lambda: self.status_var.set("美化完成 | 作者：李伟"))
            except Exception as e:
                self.root.after(0, lambda: self.beauty_log_text.insert(tk.END, f"❌ 美化失败: {str(e)}\n"))
                self.root.after(0, lambda: self.status_var.set("美化出错 | 作者：李伟"))
        threading.Thread(target=task, daemon=True).start()

    # ------------------ 页面7：批量文件重命名（支持子文件夹）------------------
    def build_rename_tab(self):
        # 文件夹选择
        folder_frame = ttk.LabelFrame(self.tab_rename, text="目标文件夹", padding=8)
        folder_frame.pack(fill=tk.X, padx=8, pady=8)
        
        self.rename_folder_var = tk.StringVar()
        ttk.Entry(folder_frame, textvariable=self.rename_folder_var, font=('Consolas', 9)).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(folder_frame, text="📁 浏览", command=self.select_rename_folder).pack(side=tk.RIGHT, padx=5)
        
        # 查找替换设置
        replace_frame = ttk.LabelFrame(self.tab_rename, text="查找与替换", padding=8)
        replace_frame.pack(fill=tk.X, padx=8, pady=8)
        
        ttk.Label(replace_frame, text="查找字符:").grid(row=0, column=0, sticky=tk.W, padx=5, pady=5)
        self.search_text_var = tk.StringVar()
        ttk.Entry(replace_frame, textvariable=self.search_text_var, width=30, font=('Consolas', 9)).grid(row=0, column=1, padx=5, pady=5)
        
        ttk.Label(replace_frame, text="替换为:").grid(row=1, column=0, sticky=tk.W, padx=5, pady=5)
        self.replace_text_var = tk.StringVar()
        ttk.Entry(replace_frame, textvariable=self.replace_text_var, width=30, font=('Consolas', 9)).grid(row=1, column=1, padx=5, pady=5)
        
        # 选项
        opt_frame = ttk.LabelFrame(self.tab_rename, text="选项", padding=8)
        opt_frame.pack(fill=tk.X, padx=8, pady=8)
        
        self.rename_preview_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(opt_frame, text="执行前预览", variable=self.rename_preview_var).pack(anchor=tk.W, padx=10, pady=2)
        
        # 是否包含子文件夹
        self.include_subfolders_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(opt_frame, text="包含子文件夹（递归处理所有子目录中的文件）", 
                        variable=self.include_subfolders_var).pack(anchor=tk.W, padx=10, pady=2)
        
        ttk.Label(opt_frame, text="⚠️ 注意：重命名操作不可撤销，请谨慎操作！", 
                  foreground="orange").pack(anchor=tk.W, padx=10, pady=5)
        
        # 按钮
        btn_frame = ttk.Frame(self.tab_rename)
        btn_frame.pack(pady=10)
        ttk.Button(btn_frame, text="🔍 预览变更", command=self.preview_rename, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="✅ 执行重命名", command=self.execute_rename, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        
        # 结果显示区域
        result_frame = ttk.LabelFrame(self.tab_rename, text="重命名结果", padding=8)
        result_frame.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)
        
        self.rename_result_text = scrolledtext.ScrolledText(result_frame, height=15, wrap=tk.WORD, font=('Consolas', 9), bg='#ffffff')
        self.rename_result_text.pack(fill=tk.BOTH, expand=True)
    
    def select_rename_folder(self):
        folder = filedialog.askdirectory(title="选择要重命名文件的文件夹")
        if folder:
            self.rename_folder_var.set(folder)
    
    def preview_rename(self):
        """预览重命名变更"""
        folder = self.rename_folder_var.get().strip()
        search_text = self.search_text_var.get().strip()
        replace_text = self.replace_text_var.get().strip()
        include_subfolders = self.include_subfolders_var.get()
        
        if not folder:
            messagebox.showerror("错误", "请选择文件夹")
            return
        if not search_text:
            messagebox.showerror("错误", "请输入要查找的字符")
            return
        
        self.rename_result_text.delete(1.0, tk.END)
        self.status_var.set("正在预览...")
        self.root.update_idletasks()
        
        def task():
            try:
                changes, count = batch_rename_files(folder, search_text, replace_text, include_subfolders, preview=True)
                if count == 0:
                    result = "📭 未找到需要重命名的文件。\n"
                else:
                    result = f"🔍 预览结果（共 {count} 个文件将被重命名）：\n\n"
                    for old_path, new_name in changes[:100]:  # 限制显示前100个
                        result += f"  {old_path}\n  → {new_name}\n\n"
                    if count > 100:
                        result += f"\n... 还有 {count - 100} 个文件未显示\n"
                    result += f"\n总计：{count} 个文件"
                
                self.root.after(0, lambda: self.rename_result_text.insert(1.0, result))
                self.root.after(0, lambda: self.status_var.set(f"预览完成 | 作者：李伟"))
            except Exception as e:
                self.root.after(0, lambda: self.rename_result_text.insert(1.0, f"❌ 预览失败: {str(e)}"))
                self.root.after(0, lambda: self.status_var.set("预览出错 | 作者：李伟"))
        
        threading.Thread(target=task, daemon=True).start()
    
    def execute_rename(self):
        """执行重命名"""
        folder = self.rename_folder_var.get().strip()
        search_text = self.search_text_var.get().strip()
        replace_text = self.replace_text_var.get().strip()
        include_subfolders = self.include_subfolders_var.get()
        
        if not folder:
            messagebox.showerror("错误", "请选择文件夹")
            return
        if not search_text:
            messagebox.showerror("错误", "请输入要查找的字符")
            return
        
        # 如果启用了预览，先询问是否确认执行
        if self.rename_preview_var.get():
            reply = messagebox.askyesno("确认", "是否先预览变更？\n\n点击“是”查看预览，点击“否”直接执行重命名。")
            if reply:
                self.preview_rename()
                return
        
        mode_text = "包含子文件夹" if include_subfolders else "仅当前文件夹"
        confirm = messagebox.askyesno("确认", 
            f"确定要将文件夹\n{folder}\n中（{mode_text}）所有文件名中的\n“{search_text}”\n替换为\n“{replace_text}”\n吗？\n\n此操作不可撤销！")
        if not confirm:
            return
        
        self.rename_result_text.delete(1.0, tk.END)
        self.status_var.set("正在重命名...")
        self.rename_result_text.insert(tk.END, "🔄 正在执行重命名，请稍候...\n")
        self.root.update_idletasks()
        
        def task():
            try:
                changes, count = batch_rename_files(folder, search_text, replace_text, include_subfolders, preview=False)
                if count == 0:
                    result = "📭 未找到需要重命名的文件。\n"
                else:
                    result = f"✅ 重命名完成！共处理 {count} 个文件：\n\n"
                    for old_path, new_name in changes[:100]:
                        result += f"  {old_path}\n  → {new_name}\n\n"
                    if count > 100:
                        result += f"\n... 还有 {count - 100} 个文件未显示\n"
                
                self.root.after(0, lambda: self.rename_result_text.delete(1.0, tk.END))
                self.root.after(0, lambda: self.rename_result_text.insert(1.0, result))
                self.root.after(0, lambda: self.status_var.set(f"重命名完成，共 {count} 个文件 | 作者：李伟"))
                if count > 0:
                    self.root.after(0, lambda: messagebox.showinfo("完成", f"成功重命名 {count} 个文件"))
            except Exception as e:
                self.root.after(0, lambda: self.rename_result_text.insert(tk.END, f"❌ 重命名失败: {str(e)}\n"))
                self.root.after(0, lambda: self.status_var.set("重命名出错 | 作者：李伟"))
        
        threading.Thread(target=task, daemon=True).start()

    def run(self):
        self.root.mainloop()

if __name__ == "__main__":
    app = UltimateFileManager()
    app.run()