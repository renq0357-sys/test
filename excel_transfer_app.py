import pandas as pd
import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk, scrolledtext
import threading
from datetime import datetime
import warnings
import subprocess
import openpyxl
from openpyxl.utils.dataframe import dataframe_to_rows
import sys
import urllib.parse

# 忽略FutureWarning警告
warnings.simplefilter(action='ignore', category=FutureWarning)

def process_multiselect_data(value, separator=','):
    """
    处理多选数据，将其拆分为多个独立值

    参数:
    value: 需要处理的值
    separator: 分隔符，默认为逗号

    返回:
    处理后的值列表
    """
    if pd.isna(value):
        return ['']

    if isinstance(value, str) and separator in value:
        return [v.strip() for v in value.split(separator)]

    return [value]

def read_excel_file(file_path, sheet_name=None, log_callback=None):
    """
    读取Excel文件，自动检测并选择合适的引擎

    参数:
    file_path: 文件路径
    sheet_name: 工作表名称
    log_callback: 日志回调函数

    返回:
    DataFrame对象或None（如果读取失败）
    """
    try:
        # 检查文件是否存在
        if not os.path.exists(file_path):
            if log_callback:
                log_callback(f"文件不存在: {os.path.basename(file_path)}")
            return None

        # 检查文件是否可读
        if not os.access(file_path, os.R_OK):
            if log_callback:
                log_callback(f"文件无法读取(权限不足): {os.path.basename(file_path)}")
            return None

        # 尝试多种读取方式
        engines_to_try = []

        if file_path.endswith('.xlsx'):
            engines_to_try = ['openpyxl', None]  # None表示让pandas自动选择
        elif file_path.endswith('.xls'):
            engines_to_try = ['xlrd', None]
        else:
            engines_to_try = [None]  # 尝试自动检测

        last_error = None
        for engine in engines_to_try:
            try:
                if sheet_name:
                    df = pd.read_excel(file_path, sheet_name=sheet_name, engine=engine)
                else:
                    df = pd.read_excel(file_path, engine=engine)

                # 检查数据是否为空
                if df.empty:
                    if log_callback:
                        log_callback(f"文件 {os.path.basename(file_path)} 读取成功但数据为空")
                    return df

                if log_callback:
                    log_callback(f"文件 {os.path.basename(file_path)} 读取成功，使用引擎: {engine if engine else 'auto'}")
                return df
            except Exception as e:
                last_error = e
                if engine and log_callback:
                    log_callback(f"使用引擎 {engine} 读取失败: {str(e)}")
                continue

        # 所有引擎都失败
        if log_callback:
            log_callback(f"所有引擎都无法读取文件: {os.path.basename(file_path)}，错误: {str(last_error)}")
        return None

    except Exception as e:
        if log_callback:
            log_callback(f"读取文件 {os.path.basename(file_path)} 时出错: {str(e)}")
        return None

def open_file_location(file_path):
    """
    打开文件所在文件夹并选中文件

    参数:
    file_path: 文件路径
    """
    try:
        if os.name == 'nt':  # Windows
            subprocess.Popen(f'explorer /select,"{os.path.normpath(file_path)}"')
        elif os.name == 'posix':  # macOS or Linux
            if sys.platform == 'darwin':  # macOS
                subprocess.Popen(['open', '-R', file_path])
            else:  # Linux
                subprocess.Popen(['xdg-open', os.path.dirname(file_path)])
    except Exception as e:
        print(f"无法打开文件位置: {e}")

def preserve_excel_formatting(target_file, new_data_df, sheet_name="商品录入", log_callback=None):
    """
    保留Excel文件的原有格式，只更新数据部分

    参数:
    target_file: 目标文件路径
    new_data_df: 包含新数据的DataFrame
    sheet_name: 目标工作表名称
    log_callback: 日志回调函数

    返回:
    成功与否和消息
    """
    try:
        # 检查文件是否存在
        if not os.path.exists(target_file):
            # 如果文件不存在，直接保存新数据到指定工作表
            with pd.ExcelWriter(target_file, engine='openpyxl') as writer:
                new_data_df.to_excel(writer, sheet_name=sheet_name, index=False)
            return True, "新文件创建成功"

        # 如果文件存在，保留原有格式
        if target_file.endswith('.xlsx'):
            # 使用openpyxl加载工作簿
            wb = openpyxl.load_workbook(target_file)

            # 检查工作表是否存在
            if sheet_name not in wb.sheetnames:
                return False, f"目标文件中不存在名为 '{sheet_name}' 的工作表"

            # 获取指定工作表
            ws = wb[sheet_name]

            # 清除现有数据（保留格式，从第二行开始清除）
            for row in ws.iter_rows(min_row=2):  # 保留标题行
                for cell in row:
                    cell.value = None

            # 添加新数据
            for r_idx, row in enumerate(dataframe_to_rows(new_data_df, index=False, header=False), 2):
                for c_idx, value in enumerate(row, 1):
                    ws.cell(row=r_idx, column=c_idx, value=value)

            # 保存工作簿
            wb.save(target_file)
            return True, f"数据更新成功，格式已保留到工作表 '{sheet_name}'"

        else:
            # 对于.xls文件，无法很好地保留格式和多工作表，使用常规方法
            if target_file.endswith('.xls'):
                new_data_df.to_excel(target_file, sheet_name=sheet_name, index=False, engine='xlrd')
            else:
                new_data_df.to_excel(target_file, sheet_name=sheet_name, index=False)
            return True, f"数据更新成功到工作表 '{sheet_name}'（.xls文件格式可能无法完全保留）"

    except Exception as e:
        return False, f"保留格式时出错: {str(e)}"

def transfer_excel_data(source_files, target_file, progress_callback=None, log_callback=None):
    """
    将多个源Excel数据按照指定条件转移到目标Excel文件中

    参数:
    source_files: 源Excel文件路径列表
    target_file: 目标Excel文件路径
    progress_callback: 进度回调函数
    log_callback: 日志回调函数
    """

    try:
        total_files = len(source_files)
        processed_files = 0

        # 检查目标文件是否存在以及是否有数据
        if os.path.exists(target_file):
            try:
                # 读取现有目标文件的"商品录入"工作表
                existing_df = read_excel_file(target_file, "商品录入", log_callback)
                if existing_df is not None and log_callback:
                    log_callback(f"找到现有目标文件的工作表 '商品录入'，包含 {len(existing_df)} 条记录")
                elif existing_df is None:
                    return False, "目标文件中不存在名为 '商品录入' 的工作表或无法读取", None
            except Exception as e:
                if log_callback:
                    log_callback(f"读取现有文件的工作表 '商品录入' 时出错: {e}")
                return False, f"读取目标文件的工作表 '商品录入' 时出错: {str(e)}", None
        else:
            existing_df = pd.DataFrame()
            if log_callback:
                log_callback("目标文件不存在，将创建新文件和工作表 '商品录入'")

        # 创建目标DataFrame结构
        target_columns = ['商品名称', '商品类目ID', '商品名称_copy', '价格', '重量', '重量单位', '货架码/位置码']

        # 创建空的目标DataFrame
        merged_df = existing_df.copy()

        # 处理每个源文件
        for source_file in source_files:
            processed_files += 1
            if progress_callback:
                progress_callback(int((processed_files / total_files) * 100),
                                  f"正在处理文件 {processed_files}/{total_files}: {os.path.basename(source_file)}")

            if log_callback:
                log_callback(f"开始处理文件: {os.path.basename(source_file)}")

            try:
                # 检查源文件是否存在
                if not os.path.exists(source_file):
                    if log_callback:
                        log_callback(f"文件不存在: {os.path.basename(source_file)}，跳过此文件")
                    continue

                # 检查文件是否可读
                if not os.access(source_file, os.R_OK):
                    if log_callback:
                        log_callback(f"文件无法读取(权限不足): {os.path.basename(source_file)}，跳过此文件")
                    continue

                # 读取源数据 - 使用正确的文件路径编码
                source_file_encoded = urllib.parse.unquote(source_file)  # 处理URL编码的路径
                source_df = read_excel_file(source_file_encoded, log_callback)
                if source_df is None:
                    if log_callback:
                        log_callback(f"无法读取文件 {os.path.basename(source_file)}，跳过此文件")
                    continue

                if log_callback:
                    log_callback(f"成功读取文件，包含 {len(source_df)} 行数据")

                # 条件5: 从文件名提取货架码/位置码
                filename = os.path.basename(source_file)
                shelf_code = filename.split('.')[0].upper()  # 提取文件名（不含扩展名）并转为大写

                # 使用列表����集所有行数据，最后一次性创建DataFrame
                all_rows = []

                # 处理数据转移
                for index, row in source_df.iterrows():
                    # 处理可能的多选数据
                    # 条件1: 原数据A列(商品类目ID)和B列(商品名称)赋值给目标F,G列
                    category_ids = process_multiselect_data(row.iloc[0])  # A列
                    product_names = process_multiselect_data(row.iloc[1])  # B列

                    # 条件2: 原数据B列(商品名称)赋值给目标A列
                    # 上面已获取product_names

                    # 条件3: 原数据G列(价格)赋值给目标M列
                    prices = process_multiselect_data(row.iloc[6] if len(row) > 6 else '')  # G列

                    # 条件4: 原数据I列(重量)和J列(重量单位)赋值给目标R,S列
                    weights = process_multiselect_data(row.iloc[8] if len(row) > 8 else '')  # I列
                    weight_units = process_multiselect_data(row.iloc[9] if len(row) > 9 else '')  # J列

                    # 确保所有列表长度一致，取最大值
                    max_length = max(
                        len(category_ids),
                        len(product_names),
                        len(prices),
                        len(weights),
                        len(weight_units)
                    )

                    # 扩展较短的列表
                    category_ids.extend([''] * (max_length - len(category_ids)))
                    product_names.extend([''] * (max_length - len(product_names)))
                    prices.extend([''] * (max_length - len(prices)))
                    weights.extend([''] * (max_length - len(weights)))
                    weight_units.extend([''] * (max_length - len(weight_units)))

                    # 为每个组合创建一行数据
                    for i in range(max_length):
                        new_row = {
                            '商品名称': product_names[i],
                            '商品类目ID': category_ids[i],
                            '商品名称_copy': product_names[i],  # 条件1的B列->G列
                            '价格': prices[i],
                            '重量': weights[i],
                            '重量单位': weight_units[i],
                            '货架码/位置码': shelf_code
                        }

                        all_rows.append(new_row)

                # 一次性创建DataFrame，避免循环拼接
                target_df = pd.DataFrame(all_rows, columns=target_columns)

                if log_callback:
                    log_callback(f"从文件 {os.path.basename(source_file)} 提取了 {len(target_df)} 条记录")

                # 增量处理：只添加新数据（基于商品名称和商品类目ID判断是否已存在）
                if len(merged_df) > 0:
                    # 创建唯一标识符
                    merged_df['unique_id'] = merged_df['商品名称'].astype(str) + '_' + merged_df['商品类目ID'].astype(str)
                    target_df['unique_id'] = target_df['商品名称'].astype(str) + '_' + target_df['商品类目ID'].astype(str)

                    # 找出新数据
                    new_data = target_df[~target_df['unique_id'].isin(merged_df['unique_id'])]

                    # 合并数据
                    merged_df = pd.concat([merged_df.drop('unique_id', axis=1),
                                           new_data.drop('unique_id', axis=1)], ignore_index=True)

                    if log_callback:
                        log_callback(f"新增 {len(new_data)} 条记录到目标文件")
                else:
                    merged_df = target_df
                    if log_callback:
                        log_callback(f"添加所有 {len(target_df)} 条记录到目标文件")

            except Exception as e:
                error_msg = f"处理文件 {os.path.basename(source_file)} 时出错: {str(e)}"
                if log_callback:
                    log_callback(error_msg)
                # 继续处理下一个文件

        # 保存到目标文件
        if progress_callback:
            progress_callback(100, "正在保存最终文件...")

        if log_callback:
            log_callback(f"正在保存最终文件到工作表 '商品录入'，共 {len(merged_df)} 条记录")

        # 确保目标目录存在
        os.makedirs(os.path.dirname(os.path.abspath(target_file)), exist_ok=True)

        # 使用保留格式的方法保存文件到指定工作表
        success, message = preserve_excel_formatting(target_file, merged_df, "商品录入", log_callback)

        if not success:
            return False, message, None

        # 获取绝对路径
        absolute_path = os.path.abspath(target_file)

        if log_callback:
            log_callback(f"文件保存完成！保存路径: {absolute_path}")

        return True, f"数据转移完成！共处理 {len(source_files)} 个文件，目标文件的工作表 '商品录入' 包含 {len(merged_df)} 条记录。\n\n保存路径: {absolute_path}", absolute_path

    except Exception as e:
        return False, f"处理过程中出错: {str(e)}", None

class ExcelTransferApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel数据转移工具 - 多文件支持")
        self.root.geometry("800x600")

        # 创建主框架
        main_frame = ttk.Frame(root, padding="20")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        # 配置网格权重
        root.columnconfigure(0, weight=1)
        root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(4, weight=1)

        # 源文件选择
        ttk.Label(main_frame, text="源Excel文件:").grid(row=0, column=0, sticky=tk.W, pady=5)

        # 创建框架用于文件列表和按钮
        source_frame = ttk.Frame(main_frame)
        source_frame.grid(row=0, column=1, columnspan=2, sticky=(tk.W, tk.E), padx=5, pady=5)
        source_frame.columnconfigure(0, weight=1)

        # 文件列表文本框
        self.source_files_text = scrolledtext.ScrolledText(source_frame, height=4, width=50)
        self.source_files_text.grid(row=0, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=5)

        # 按钮框架
        source_buttons_frame = ttk.Frame(source_frame)
        source_buttons_frame.grid(row=1, column=0, columnspan=2, sticky=tk.W, pady=5)

        ttk.Button(source_buttons_frame, text="添加文件...", command=self.add_source_files).pack(side=tk.LEFT, padx=5)
        ttk.Button(source_buttons_frame, text="清除列表", command=self.clear_source_files).pack(side=tk.LEFT, padx=5)

        # 目标文件选择
        ttk.Label(main_frame, text="目标Excel文件:").grid(row=1, column=0, sticky=tk.W, pady=5)
        self.target_path = tk.StringVar()
        ttk.Entry(main_frame, textvariable=self.target_path, width=50).grid(row=1, column=1, sticky=(tk.W, tk.E), padx=5, pady=5)
        ttk.Button(main_frame, text="浏览...", command=self.browse_target).grid(row=1, column=2, padx=5, pady=5)

        # 日志框
        ttk.Label(main_frame, text="处理日志:").grid(row=2, column=0, sticky=tk.W, pady=10)
        self.log_text = scrolledtext.ScrolledText(main_frame, height=10, width=70)
        self.log_text.grid(row=3, column=0, columnspan=3, sticky=(tk.W, tk.E, tk.N, tk.S), padx=5, pady=5)

        # 进度条
        ttk.Label(main_frame, text="进度:").grid(row=4, column=0, sticky=tk.W, pady=10)
        self.progress = ttk.Progressbar(main_frame, mode='determinate')
        self.progress.grid(row=4, column=1, columnspan=2, sticky=(tk.W, tk.E), padx=5, pady=10)

        # 状态标签
        self.status_label = ttk.Label(main_frame, text="准备就绪")
        self.status_label.grid(row=5, column=0, columnspan=3, sticky=tk.W, pady=5)

        # 按钮框架
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=6, column=0, columnspan=3, pady=20)

        # 开始按钮
        self.start_button = ttk.Button(button_frame, text="开始处理", command=self.start_processing)
        self.start_button.pack(side=tk.LEFT, padx=10)

        # 打开文件夹按钮（初始状态为禁用）
        self.open_folder_button = ttk.Button(button_frame, text="打开保存位置", command=self.open_save_location, state=tk.DISABLED)
        self.open_folder_button.pack(side=tk.LEFT, padx=10)

        # 退出按钮
        ttk.Button(button_frame, text="退出", command=root.quit).pack(side=tk.LEFT, padx=10)

        # 存储源文件列表
        self.source_files = []

        # 存储最后保存的文件路径
        self.last_save_path = None

        # 添加说明标签
        info_label = ttk.Label(main_frame, text="支持.xls和.xlsx格式文件，可同时选择多个源文件", font=("Arial", 9))
        info_label.grid(row=7, column=0, columnspan=3, pady=10)

        # 添加格式保留说明
        format_info = ttk.Label(main_frame, text="注意: 此版���会尽量保留目标文件的格式，但复杂格式可能无法完全保留",
                                font=("Arial", 9), foreground="blue")
        format_info.grid(row=8, column=0, columnspan=3, pady=5)

    def add_source_files(self):
        filenames = filedialog.askopenfilenames(
            title="选择源Excel文件",
            filetypes=[("Excel文件", "*.xlsx *.xls"), ("所有文件", "*.*")]
        )
        if filenames:
            # 处理文件名中的特殊字符和空格
            processed_files = []
            for file in filenames:
                # 确保文件路径正确编码
                processed_files.append(urllib.parse.unquote(file))

            self.source_files.extend(processed_files)
            self.update_source_files_display()

    def clear_source_files(self):
        self.source_files = []
        self.source_files_text.delete(1.0, tk.END)

    def update_source_files_display(self):
        self.source_files_text.delete(1.0, tk.END)
        for file in self.source_files:
            self.source_files_text.insert(tk.END, f"{os.path.basename(file)}\n")

    def browse_target(self):
        filename = filedialog.asksaveasfilename(
            title="选择或创建目标Excel文件",
            defaultextension=".xlsx",
            filetypes=[("Excel文件", "*.xlsx"), ("Excel 97-2003", "*.xls"), ("所有文件", "*.*")]
        )
        if filename:
            self.target_path.set(filename)

    def update_progress(self, value, message):
        self.progress['value'] = value
        self.status_label.config(text=message)
        self.root.update_idletasks()

    def log_message(self, message):
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.insert(tk.END, f"[{timestamp}] {message}\n")
        self.log_text.see(tk.END)  # 自动滚动到底部
        self.root.update_idletasks()

    def open_save_location(self):
        """打开保存文件的位置"""
        if self.last_save_path and os.path.exists(self.last_save_path):
            open_file_location(self.last_save_path)
        else:
            messagebox.showwarning("警告", "无法找到保存的文件或路径无效")

    def start_processing(self):
        if not self.source_files:
            messagebox.showerror("错误", "请先选择至少一个源文件！")
            return

        target_file = self.target_path.get()

        if not target_file:
            messagebox.showerror("错误", "请先选择目标文件！")
            return

        # 禁用开始按钮，防止重复点击
        self.start_button.config(state=tk.DISABLED)
        self.open_folder_button.config(state=tk.DISABLED)

        # 清空日志
        self.log_text.delete(1.0, tk.END)
        self.log_message("开始处理...")

        # 使用线程处理，避免界面冻结
        def process_thread():
            success, message, save_path = transfer_excel_data(
                self.source_files,
                target_file,
                self.update_progress,
                self.log_message
            )

            # 在主线程中更新UI
            self.root.after(0, lambda: self.processing_done(success, message, save_path))

        thread = threading.Thread(target=process_thread)
        thread.daemon = True
        thread.start()

    def processing_done(self, success, message, save_path):
        # 启用开始按钮
        self.start_button.config(state=tk.NORMAL)

        # 存储保存路径
        self.last_save_path = save_path

        if success:
            self.log_message(message)
            # 启用打开文件夹按钮
            self.open_folder_button.config(state=tk.NORMAL)

            # 创建自定义消息框
            result_window = tk.Toplevel(self.root)
            result_window.title("处理完成")
            result_window.geometry("500x200")
            result_window.transient(self.root)
            result_window.grab_set()

            # 居中显示
            result_window.update_idletasks()
            x = self.root.winfo_x() + (self.root.winfo_width() - result_window.winfo_width()) // 2
            y = self.root.winfo_y() + (self.root.winfo_height() - result_window.winfo_height()) // 2
            result_window.geometry(f"+{x}+{y}")

            # 添加内容
            ttk.Label(result_window, text="数据处理完成！", font=("Arial", 12, "bold")).pack(pady=10)
            ttk.Label(result_window, text=message, wraplength=400).pack(pady=5, padx=20)

            # 添加按钮框架
            button_frame = ttk.Frame(result_window)
            button_frame.pack(pady=10)

            ttk.Button(button_frame, text="打开保存位置",
                       command=lambda: [open_file_location(self.last_save_path), result_window.destroy()]).pack(side=tk.LEFT, padx=5)
            ttk.Button(button_frame, text="确定", command=result_window.destroy).pack(side=tk.LEFT, padx=5)
        else:
            self.log_message(f"错误: {message}")
            messagebox.showerror("错误", message)

if __name__ == "__main__":
    # 检查必要的库是否已安装
    try:
        import openpyxl
    except ImportError:
        print("错误: 未安装openpyxl库，请运行: pip install openpyxl")
        exit(1)

    try:
        import xlrd
    except ImportError:
        print("警告: 未安装xlrd库，.xls文件可能无法读取。请运行: pip install xlrd")

    root = tk.Tk()
    app = ExcelTransferApp(root)
    root.mainloop()