import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
import shutil
import os
import stat
from typing import Dict, List, Optional

# 尝试导入 pandas，如果不存在则使用 openpyxl
try:
    import pandas as pd
    PANDAS_AVAILABLE = True
except ImportError:
    PANDAS_AVAILABLE = False

try:
    import openpyxl
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False


class ColumnMapperDialog(tk.Toplevel):
    """列映射对话框"""
    
    STANDARD_COLUMNS = {
        "物料名称": {"required": True, "aliases": ["Name", "品名", "描述", "Description", "物料描述", "物料名称","物料属性"]},
        "规格参数": {"required": True, "aliases": ["Description", "Spec", "规格", "型号", "参数", "规格参数"]},
        "位号": {"required": True, "aliases": ["Designator", "位号", "Reference", "RefDes", "Designators"]},
        "用量": {"required": False, "aliases": ["Quantity", "QTY", "数量", "Qty", "使用量", "用量"]},
        "制造商1": {"required": False, "aliases": ["MFR", "Manufacturer", "原厂", "品牌商", "厂家"]},
#        "制造商2": {"required": False, "aliases": ["MFR", "Manufacturer", "原厂", "品牌商", "厂家"]},

        "物料编码": {"required": False, "aliases": ["PN.", "料号", "物料号", "Part Number", "PN", "Code", "物料编码"]},   
        "封装": {"required": False, "aliases": ["Package", "封装形式", "Footprint", "封装类型", "封装"]},
        "制程": {"required": False, "aliases": ["Processing", "工艺", "Process", "生产制程", "制程"]},
        "基数": {"required": False, "aliases": ["BaseQTY", "基数", "Base Qty", "母件数量", "母件基数","底数"]},
        "原厂料号": {"required": False, "aliases": ["MFR PN", "MPN", "Manufacturer PN", "原厂编码"]},
        "贴片层": {"required": False, "aliases": ["Layer", "Mount Layer", "层面", "顶层/底层", "Top/Bottom"]},
    }



    # 新增：获取必填字段列表
    def get_required_columns():
        """获取所有必填字段"""
        return [name for name, config in STANDARD_COLUMNS.items() if config["required"]]

# 新增：获取必填字段显示文本
    def get_required_columns_text():
        """获取必填字段的友好显示文本"""
        required = get_required_columns()
        return "、".join(required)


    def __init__(self, parent, excel_columns: List[str], current_mapping: Optional[Dict] = None, header_row: int = 1):
        """
        :param excel_columns: Excel 文件中的列名
        :param current_mapping: 当前的列映射关系，格式为 {excel_column: mapping_column}
        :param header_row: 表头所在行数，默认为 1
        """
        super().__init__(parent)
        self.title(f"列映射设置 (表头在第 {header_row} 行)")
        self.geometry("950x700")
        self.resizable(True, True)
        self.excel_columns = excel_columns
        self.mapping_result = None
        self.current_mapping = current_mapping or {}
        self.header_row = header_row
        self.selected_source = None
        self.temp_mapping = {}
        
        self.transient(parent)
        self.grab_set()   # 设置模态,锁定窗口
        
        self.create_widgets()
        self.load_current_mapping()
        
        self.update_idletasks()
        x = (self.winfo_screenwidth() - self.winfo_width()) // 2
        y = (self.winfo_screenheight() - self.winfo_height()) // 2
        self.geometry(f"+{x}+{y}")
        
        self.protocol("WM_DELETE_WINDOW", self.cancel)
        
    def create_widgets(self):
        """创建控件"""
        # 顶部说明
        header_frame = tk.Frame(self, bg='#e3f2fd', padx=10, pady=10)
        header_frame.pack(fill='x', padx=10, pady=5)
        
        tk.Label(
            header_frame,
            text="操作步骤：1.点击左侧原始列选中  →  2.点击右侧【映射到此处】按钮完成映射",
            font=('Microsoft YaHei', 11, 'bold'),
            bg='#e3f2fd',
            fg='#1565c0'
        ).pack()


        
        
        # 主内容区
        main_frame = tk.Frame(self)
        main_frame.pack(fill='both', expand=True, padx=10, pady=5)
        
        # 左侧：原始列
        left_frame = tk.LabelFrame(main_frame, text="📋 Excel 原始列（点击选中）", font=('Microsoft YaHei', 10, 'bold'))
        left_frame.pack(side='left', fill='both', expand=True, padx=(0, 5))
        
        # 搜索
        search_frame = tk.Frame(left_frame)
        search_frame.pack(fill='x', padx=5, pady=5)
        
        tk.Label(search_frame, text="🔍", font=('Microsoft YaHei', 10)).pack(side='left')
        self.search_var = tk.StringVar()
        self.search_var.trace('w', self.filter_columns)
        ttk.Entry(search_frame, textvariable=self.search_var, font=('Microsoft YaHei', 9)).pack(
            side='left', fill='x', expand=True, padx=5
        )
        
        # 列表框
        list_frame = tk.Frame(left_frame)
        list_frame.pack(fill='both', expand=True, padx=5, pady=5)
        
        self.source_listbox = tk.Listbox(
            list_frame,
            font=('Microsoft YaHei', 10),
            selectmode='single',
            exportselection=False,
            activestyle='none'
        )
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.source_listbox.yview)
        self.source_listbox.configure(yscrollcommand=scrollbar.set)
        
        self.source_listbox.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')
        
        # 填充数据
        self.all_columns = self.excel_columns.copy()
        for col in self.excel_columns:
            self.source_listbox.insert('end', col)
            
        self.source_listbox.bind('<<ListboxSelect>>', self.on_source_select)
        
        # 中间：操作区
        center_frame = tk.Frame(main_frame, width=150)
        center_frame.pack(side='left', fill='y', padx=5)
        center_frame.pack_propagate(False)
        
        # 当前选中
        selected_frame = tk.LabelFrame(center_frame, text="当前选中", font=('Microsoft YaHei', 9))
        selected_frame.pack(fill='x', pady=(20, 10), padx=5)
        
        self.selected_label = tk.Label(
            selected_frame,
            text="请点击左侧\n选择一列",
            font=('Microsoft YaHei', 10),
            fg='#999999',
            wraplength=130,
            justify='center',
            height=4
        )
        self.selected_label.pack(pady=10)
        
        # 操作按钮
        btn_frame = tk.Frame(center_frame)
        btn_frame.pack(fill='x', pady=10, padx=5)
        
        ttk.Button(
            btn_frame,
            text="🔄 自动匹配",
            command=self.auto_match
        ).pack(fill='x', pady=5)
        
        ttk.Button(
            btn_frame,
            text="❌ 清除全部",
            command=self.clear_all_mapping
        ).pack(fill='x', pady=5)
        
        # 统计
        self.stats_label = tk.Label(
            center_frame,
            text="已映射: 0/9\n必填: 0/3",
            font=('Microsoft YaHei', 10, 'bold'),
            fg='#666666',
            justify='center'
        )
        self.stats_label.pack(pady=20)
        
        # 右侧：标准字段
        right_frame = tk.LabelFrame(main_frame, text="🎯 标准字段映射（点击按钮映射）", font=('Microsoft YaHei', 10, 'bold'))
        right_frame.pack(side='left', fill='both', expand=True, padx=(5, 0))
        
        # Canvas
        canvas_frame = tk.Frame(right_frame)
        canvas_frame.pack(fill='both', expand=True, padx=5, pady=5)
        
        self.canvas = tk.Canvas(canvas_frame, highlightthickness=0)
        scrollbar = ttk.Scrollbar(canvas_frame, orient="vertical", command=self.canvas.yview)
        self.mapping_frame = tk.Frame(self.canvas)
        
        self.mapping_frame.bind(
            "<Configure>",
            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        )
        
        self.canvas.create_window((0, 0), window=self.mapping_frame, anchor="nw", width=420)
        self.canvas.configure(yscrollcommand=scrollbar.set)
        
        self.canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        self.canvas.bind_all("<MouseWheel>", self.on_mousewheel)
        
        # 创建映射行
        self.mapping_widgets = {}
        self.mapping_vars = {}
        for std_col, config in self.STANDARD_COLUMNS.items():
            self.create_mapping_row(std_col, config)
        
        # 底部按钮
        bottom_frame = tk.Frame(self)
        bottom_frame.pack(fill='x', padx=20, pady=15)
        
        self.required_label = tk.Label(
            bottom_frame,
            text="⚠️ 必填字段未映射完整",
            font=('Microsoft YaHei', 10),
            fg='#e74c3c'
        )
        self.required_label.pack(side='left')
        
        ttk.Button(
            bottom_frame,
            text="确定",
            command=self.confirm,
            width=12
        ).pack(side='right', padx=5)
        
        ttk.Button(
            bottom_frame,
            text="取消",
            command=self.cancel,
            width=12
        ).pack(side='right', padx=5)
        
        self.update_stats()
        
    def create_mapping_row(self, std_col: str, config: dict):
        """创建映射行"""
        row = tk.Frame(self.mapping_frame, relief='groove', borderwidth=1, padx=5, pady=5)
        row.pack(fill='x', pady=3, padx=2)
        
        # 左侧信息
        info_frame = tk.Frame(row)
        info_frame.pack(side='left', fill='both', expand=True)
        
        # 字段名
        label_text = f"*{std_col}" if config["required"] else std_col
        name_label = tk.Label(
            info_frame,
            text=label_text,
            font=('Microsoft YaHei', 10, 'bold' if config["required"] else 'normal'),
            anchor='w'
        )
        name_label.pack(fill='x')
        
        # 别名
        aliases_text = f"别名: {', '.join(config['aliases'][:2])}"
        tk.Label(
            info_frame,
            text=aliases_text,
            font=('Microsoft YaHei', 8),
            fg='#666666',
            anchor='w'
        ).pack(fill='x')
        
        # 当前映射显示
        self.mapping_vars[std_col] = tk.StringVar(value="未映射")
        
        mapped_label = tk.Label(
            info_frame,
            textvariable=self.mapping_vars[std_col],
            font=('Microsoft YaHei', 9),
            fg='#999999',
            bg='#f5f5f5',
            relief='sunken',
            padx=5
        )
        mapped_label.pack(fill='x', pady=(2, 0))
        
        # 右侧按钮
        btn_frame = tk.Frame(row)
        btn_frame.pack(side='right', padx=5)
        
        # 映射按钮
        map_btn = tk.Button(
            btn_frame,
            text="映射到此处",
            font=('Microsoft YaHei', 9),
            bg='#2196f3',
            fg='white',
            command=lambda s=std_col: self.map_to_field(s),
            width=12
        )
        map_btn.pack(pady=2)
        
        # 清除按钮
        clear_btn = tk.Button(
            btn_frame,
            text="清除",
            font=('Microsoft YaHei', 8),
            command=lambda s=std_col: self.clear_mapping(s),
            state='disabled',
            width=12
        )
        clear_btn.pack(pady=2)
        
        self.mapping_widgets[std_col] = {
            'row': row,
            'map_btn': map_btn,
            'clear_btn': clear_btn,
            'mapped_label': mapped_label,
            'config': config
        }
        
    def on_mousewheel(self, event):
        self.canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        
    def filter_columns(self, *args):
        search = self.search_var.get().lower()
        self.source_listbox.delete(0, 'end')
        
        for col in self.all_columns:
            if search in col.lower():
                self.source_listbox.insert('end', col)
                
    def on_source_select(self, event=None):
        selection = self.source_listbox.curselection()
        if not selection:
            return
            
        self.selected_source = self.source_listbox.get(selection[0])
        
        self.selected_label.config(
            text=f"已选择:\n【{self.selected_source}】",
            fg='#2196f3',
            font=('Microsoft YaHei', 10, 'bold')
        )
        
    def map_to_field(self, std_col: str):
        """映射到指定字段"""
        if not self.selected_source:
            messagebox.showwarning("提示", "请先点击左侧列表选择一个原始列！", parent=self)
            return
            
        # 检查是否已被其他字段使用
        for other_col, mapped_col in list(self.temp_mapping.items()):
            if mapped_col == self.selected_source and other_col != std_col:
                if messagebox.askyesno(
                    "确认",
                    f"【{self.selected_source}】已映射到【{other_col}】，\n是否重新映射到【{std_col}】？",
                    parent=self
                ):
                    del self.temp_mapping[other_col]
                    self.update_mapping_display(other_col)
                else:
                    return
        
        # 执行映射
        self.temp_mapping[std_col] = self.selected_source
        self.update_mapping_display(std_col)
        self.update_stats()
        
        # 闪烁效果
        self.flash_row(std_col, '#d4edda')
        
    def update_mapping_display(self, std_col: str):
        """更新单个字段的显示状态"""
        widgets = self.mapping_widgets[std_col]
        mapped_col = self.temp_mapping.get(std_col, "未映射")
        
        self.mapping_vars[std_col].set(mapped_col)
        
        if mapped_col != "未映射":
            widgets['mapped_label'].config(
                fg='#155724',
                bg='#d4edda',
                font=('Microsoft YaHei', 9, 'bold')
            )
            widgets['row'].config(bg='#d4edda')
            widgets['map_btn'].config(text="更换映射", bg='#ff9800')
            widgets['clear_btn'].config(state='normal')
        else:
            widgets['mapped_label'].config(
                fg='#999999',
                bg='#f5f5f5',
                font=('Microsoft YaHei', 9)
            )
            widgets['row'].config(bg='#f0f0f0')
            widgets['map_btn'].config(text="映射到此处", bg='#2196f3')
            widgets['clear_btn'].config(state='disabled')
            
    def clear_mapping(self, std_col: str):
        """清除单个映射"""
        if std_col in self.temp_mapping:
            del self.temp_mapping[std_col]
            self.update_mapping_display(std_col)
            self.update_stats()
            
    def clear_all_mapping(self):
        """清除全部映射"""
        self.temp_mapping.clear()
        for std_col in self.STANDARD_COLUMNS:
            self.update_mapping_display(std_col)
        self.update_stats()
        self.selected_source = None
        self.selected_label.config(
            text="请点击左侧\n选择一列",
            fg='#999999',
            font=('Microsoft YaHei', 10)
        )
        self.source_listbox.selection_clear(0, 'end')
        
    def flash_row(self, std_col: str, color: str):
        widgets = self.mapping_widgets[std_col]
        widgets['row'].config(bg='#ffeb3b')
        self.after(200, lambda: widgets['row'].config(bg=color))
        
    def update_stats(self):
        total = len(self.STANDARD_COLUMNS)
        mapped = len(self.temp_mapping)
        required_mapped = sum(1 for col in self.STANDARD_COLUMNS 
                            if self.STANDARD_COLUMNS[col]["required"] and col in self.temp_mapping)
        required_total = sum(1 for col in self.STANDARD_COLUMNS if self.STANDARD_COLUMNS[col]["required"])
        
        self.stats_label.config(text=f"已映射: {mapped}/{total}\n必填: {required_mapped}/{required_total}")
        
        if required_mapped < required_total:
            missing = [col for col in self.STANDARD_COLUMNS 
                      if self.STANDARD_COLUMNS[col]["required"] and col not in self.temp_mapping]
            self.required_label.config(
                text=f"⚠️ 必填字段未映射: {', '.join(missing)}",
                fg='#e74c3c'
            )
        else:
            self.required_label.config(
                text=f"✅ 所有必填字段已映射 ({mapped}/{total})",
                fg='#27ae60'
            )
            
    def load_current_mapping(self):
        """加载已有映射"""
        if self.current_mapping:
            self.temp_mapping = self.current_mapping.copy()
            for std_col in self.temp_mapping:
                self.update_mapping_display(std_col)
            self.update_stats()
            
    def auto_match(self):
        """自动匹配"""
        for std_col, config in self.STANDARD_COLUMNS.items():
            if std_col in self.temp_mapping:
                continue
                
            # 直接匹配
            if std_col in self.excel_columns:
                self.temp_mapping[std_col] = std_col
                self.update_mapping_display(std_col)
                continue
                
            # 别名匹配
            for alias in config["aliases"]:
                for excel_col in self.excel_columns:
                    if (alias.lower() == excel_col.lower() or 
                        alias.lower() in excel_col.lower()):
                        if excel_col not in self.temp_mapping.values():
                            self.temp_mapping[std_col] = excel_col
                            self.update_mapping_display(std_col)
                            break
                if std_col in self.temp_mapping:
                    break
                    
        self.update_stats()
        
    def confirm(self):
        missing_required = [col for col in self.STANDARD_COLUMNS 
                          if self.STANDARD_COLUMNS[col]["required"] and col not in self.temp_mapping]
        
        if missing_required:
            messagebox.showwarning("必填字段缺失", f"以下必填字段未映射：\n" + "\n".join(missing_required), parent=self)
            return
            
        self.mapping_result = self.temp_mapping.copy()
        self.grab_release()
        self.destroy()
        
    def cancel(self):
        self.mapping_result = None
        self.grab_release()
        self.destroy()
        
    def get_result(self):
        return self.mapping_result


class BOMToolGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("BOM 自动处理工具")
        self.root.geometry("1000x800")
        self.root.minsize(900, 700)
        
        self.current_file = None
        self.column_mapping = {}
        self.excel_columns = []
        self.header_row = 1
        self.preview_data_raw = []
        
        self.create_widgets()
        
    def create_widgets(self):
        # 标题
        header = tk.Frame(self.root, bg='#2c3e50', height=60)
        header.pack(fill='x')
        header.pack_propagate(False)
        
        tk.Label(header, text="BOM 自动处理工具", font=('Microsoft YaHei', 20, 'bold'), fg='white', bg='#2c3e50').pack(expand=True)
        
        main_container = tk.Frame(self.root)
        main_container.pack(fill='both', expand=True, padx=20, pady=10)
        
        # 文件选择
        file_frame = tk.LabelFrame(main_container, text="文件选择", font=('Microsoft YaHei', 10, 'bold'), padx=15, pady=10)
        file_frame.pack(fill='x', pady=5)
        
        path_row = tk.Frame(file_frame)
        path_row.pack(fill='x')
        
        self.path_var = tk.StringVar()
        ttk.Entry(path_row, textvariable=self.path_var, font=('Microsoft YaHei', 10), width=50).pack(side='left', padx=(0, 10), fill='x', expand=True)
        ttk.Button(path_row, text="浏览...", command=self.browse_file, width=12).pack(side='left', padx=2)
        
        # 表头设置区域
        header_config_frame = tk.LabelFrame(main_container, text="步骤1：设置表头位置（观察下方预览，选择正确的表头行）", 
                                          font=('Microsoft YaHei', 10, 'bold'), padx=15, pady=10)
        header_config_frame.pack(fill='x', pady=5)
        
        header_control_row = tk.Frame(header_config_frame)
        header_control_row.pack(fill='x')
        
        tk.Label(header_control_row, text="表头所在行号:", font=('Microsoft YaHei', 10)).pack(side='left')
        
        # 使用 trace 监听变量变化（修复手动输入无效问题）
        self.header_row_var = tk.IntVar(value=1)
        self.header_row_var.trace('w', self.on_header_row_change_trace)
        
        self.header_spinbox = tk.Spinbox(
            header_control_row,
            from_=1,
            to=20,
            textvariable=self.header_row_var,
            width=5,
            font=('Microsoft YaHei', 10)
            # 删除 command 参数，改用 trace 监听
        )
        self.header_spinbox.pack(side='left', padx=5)
        
        # 快速设置按钮
        quick_btn_frame = tk.Frame(header_control_row)
        quick_btn_frame.pack(side='left', padx=10)
        
        for i in range(1, 6):
            ttk.Button(quick_btn_frame, text=f"第{i}行", 
                      command=lambda x=i: self.set_header_row(x)).pack(side='left', padx=2)
        
        self.header_status_label = tk.Label(header_control_row, text="当前: 第1行", font=('Microsoft YaHei', 9), fg='#27ae60')
        self.header_status_label.pack(side='left', padx=20)
        
        # 提示标签
        tk.Label(header_config_frame, 
                text="💡 提示：观察下方表格，找到包含'物料编码'、'物料名称'等字段的那一行，点击对应行号按钮或手动输入行号",
                font=('Microsoft YaHei', 9), fg='#666666').pack(anchor='w', pady=(5, 0))
        
        # 原始数据预览
        preview_raw_frame = tk.Frame(header_config_frame)
        preview_raw_frame.pack(fill='both', expand=True, pady=10)
        
        tk.Label(preview_raw_frame, text="文件前10行预览（绿色高亮行为当前选中的表头行）:", 
                font=('Microsoft YaHei', 9, 'bold'), fg='#333333').pack(anchor='w')
        
        self.raw_preview_tree = ttk.Treeview(preview_raw_frame, show='headings', height=5)
        raw_scroll_y = ttk.Scrollbar(preview_raw_frame, orient="vertical", command=self.raw_preview_tree.yview)
        raw_scroll_x = ttk.Scrollbar(preview_raw_frame, orient="horizontal", command=self.raw_preview_tree.xview)
        self.raw_preview_tree.configure(yscrollcommand=raw_scroll_y.set, xscrollcommand=raw_scroll_x.set)
        
        self.raw_preview_tree.pack(side='left', fill='both', expand=True)
        raw_scroll_y.pack(side='right', fill='y')
        raw_scroll_x.pack(side='bottom', fill='x')
        
        self.raw_preview_tree.tag_configure('header_row', background='#d4edda', font=('Microsoft YaHei', 9, 'bold'))
        self.raw_preview_tree.tag_configure('normal_row', background='white')
        
        # 步骤2：列映射配置
        mapping_frame = tk.LabelFrame(main_container, text="步骤2：配置列映射（设置好表头后点击'检测并配置'）", 
                                     font=('Microsoft YaHei', 10, 'bold'), padx=15, pady=10)
        mapping_frame.pack(fill='x', pady=5)
        
        control_row = tk.Frame(mapping_frame)
        control_row.pack(fill='x')
        
        self.mapping_status = tk.Label(control_row, text="未配置", font=('Microsoft YaHei', 10), fg='#e74c3c', width=15, anchor='w')
        self.mapping_status.pack(side='left')
        
        self.detected_cols_label = tk.Label(control_row, text="请先设置表头行", font=('Microsoft YaHei', 9), fg='#999999')
        self.detected_cols_label.pack(side='left', padx=20)
        
        btn_frame = tk.Frame(control_row)
        btn_frame.pack(side='right')
        
        # 主要操作按钮 - 检测并配置
        self.detect_btn = tk.Button(btn_frame, text="🔍 检测并配置列映射", command=self.detect_and_configure, 
                                   font=('Microsoft YaHei', 9, 'bold'), bg='#2196f3', fg='white', 
                                   activebackground='#1976d2', width=18)
        self.detect_btn.pack(side='left', padx=2)
        
        ttk.Button(btn_frame, text="保存预设", command=self.save_preset, width=12).pack(side='left', padx=2)
        ttk.Button(btn_frame, text="加载预设", command=self.load_preset, width=12).pack(side='left', padx=2)
        
        # 映射预览
        preview_frame = tk.Frame(mapping_frame)
        preview_frame.pack(fill='both', expand=True, pady=10)
        
        columns = ("标准字段", "Excel列名", "类型", "状态")
        self.mapping_tree = ttk.Treeview(preview_frame, columns=columns, show='headings', height=4)
        
        for col in columns:
            self.mapping_tree.heading(col, text=col)
            self.mapping_tree.column(col, width=150, anchor='center')
            
        scrollbar = ttk.Scrollbar(preview_frame, orient="vertical", command=self.mapping_tree.yview)
        self.mapping_tree.configure(yscrollcommand=scrollbar.set)
        
        self.mapping_tree.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')
        
        # 数据预览
        data_frame = tk.LabelFrame(main_container, text="映射后数据预览（前5行）", font=('Microsoft YaHei', 10, 'bold'), padx=15, pady=10)
        data_frame.pack(fill='both', expand=True, pady=5)
        
        self.preview_tree = ttk.Treeview(data_frame, show='headings', height=4)
        preview_scroll_y = ttk.Scrollbar(data_frame, orient="vertical", command=self.preview_tree.yview)
        preview_scroll_x = ttk.Scrollbar(data_frame, orient="horizontal", command=self.preview_tree.xview)
        self.preview_tree.configure(yscrollcommand=preview_scroll_y.set, xscrollcommand=preview_scroll_x.set)
        
        self.preview_tree.pack(side='left', fill='both', expand=True)
        preview_scroll_y.pack(side='right', fill='y')
        preview_scroll_x.pack(side='bottom', fill='x')
        
        # 操作按钮
        action_frame = tk.Frame(main_container)
        action_frame.pack(fill='x', pady=10)
        
        self.process_btn = tk.Button(action_frame, text="开始处理", font=('Microsoft YaHei', 12, 'bold'), 
                                    bg='#27ae60', fg='white', width=20, height=2, 
                                    command=self.process_file, state='disabled')
        self.process_btn.pack(side='right')
        
        # 日志
        log_frame = tk.LabelFrame(main_container, text="操作日志", font=('Microsoft YaHei', 9), padx=5, pady=5)
        log_frame.pack(fill='x', pady=5)
        
        self.log_text = tk.Text(log_frame, height=3, font=('Consolas', 9), state='disabled', bg='#f8f9fa')
        self.log_text.pack(fill='x')
        
    def log(self, message):
        self.log_text.config(state='normal')
        self.log_text.insert('end', f"{message}\n")
        self.log_text.see('end')
        self.log_text.config(state='disabled')
        
    def browse_file(self):
        """选择文件 - 只加载预览，不自动打开映射"""
        file_path = filedialog.askopenfilename(
            title="选择 BOM 文件",
            filetypes=[("Excel 文件", "*.xlsx *.xls"), ("CSV 文件", "*.csv"), ("所有文件", "*.*")]
        )
        if file_path:
            self.path_var.set(file_path)
            self.current_file = file_path
            self.log(f"已选择文件: {file_path}")
            
            # 重置状态
            self.column_mapping = {}
            self.excel_columns = []
            self.mapping_status.config(text="未配置", fg='#e74c3c')
            self.detected_cols_label.config(text="请先设置表头行，然后点击'检测并配置列映射'", fg='#999999')
            self.process_btn.config(state='disabled')
            
            # 清空表格
            for item in self.mapping_tree.get_children():
                self.mapping_tree.delete(item)
            for item in self.preview_tree.get_children():
                self.preview_tree.delete(item)
            
            # 只加载预览，不自动检测
            self.load_raw_preview()
            self.log("请观察上方预览表格，选择正确的表头行，然后点击'检测并配置列映射'")
            
    def set_header_row(self, row):
        """快速设置表头行"""
        self.header_row_var.set(row)  # 这会触发 trace，自动调用 on_header_row_change_trace
        
    def on_header_row_change_trace(self, *args):
        """表头行号变化时触发（支持手动输入、箭头点击和快速按钮）"""
        try:
            value = self.header_row_var.get()
            if 1 <= value <= 20:
                self.header_row = value
                self.header_status_label.config(text=f"当前: 第{value}行")
                self.highlight_header_row()
                
                if self.current_file:
                    self.detected_cols_label.config(
                        text=f"已设置表头为第{value}行，点击'检测并配置列映射'继续",
                        fg='#2196f3'
                    )
                    self.log(f"表头行设置为第 {value} 行")
        except Exception:
            pass  # 输入非数字或空值时忽略
            
    def load_raw_preview(self):
        """加载原始数据预览"""
        if not self.current_file:
            return
        try:
            if PANDAS_AVAILABLE:
                df_raw = pd.read_excel(self.current_file, nrows=10, header=None)
            else:
                wb = openpyxl.load_workbook(self.current_file, read_only=True, data_only=True)
                ws = wb.active
                data = []
                for i, row in enumerate(ws.iter_rows(values_only=True), 1):
                    if i > 10:
                        break
                    data.append([str(cell) if cell is not None else "" for cell in row])
                df_raw = pd.DataFrame(data)
                wb.close()
                
            self.preview_data_raw = df_raw
            num_cols = len(df_raw.columns)
            col_names = [f"列{i+1}" for i in range(num_cols)]
            self.raw_preview_tree['columns'] = col_names
            
            for i, col in enumerate(col_names):
                self.raw_preview_tree.heading(col, text=col)
                self.raw_preview_tree.column(col, width=100, anchor='center')
                
            for item in self.raw_preview_tree.get_children():
                self.raw_preview_tree.delete(item)
                
            for idx, row in df_raw.iterrows():
                values = [str(val)[:30] for val in row.values]
                row_num = idx + 1
                if row_num == self.header_row:
                    tag = 'header_row'
                    values = [f"【表头】{v}" for v in values]
                else:
                    tag = 'normal_row'
                self.raw_preview_tree.insert('', 'end', values=values, tags=(tag,))
                
        except Exception as e:
            self.log(f"加载预览失败: {e}")
            
    def highlight_header_row(self):
        """高亮当前选中的表头行"""
        for item in self.raw_preview_tree.get_children():
            self.raw_preview_tree.delete(item)
        if self.preview_data_raw is None or self.preview_data_raw.empty:
            return
        for idx, row in self.preview_data_raw.iterrows():
            values = [str(val)[:30] for val in row.values]
            row_num = idx + 1
            if row_num == self.header_row:
                tag = 'header_row'
                values = [f"【表头】{v}" for v in values]
            else:
                tag = 'normal_row'
            self.raw_preview_tree.insert('', 'end', values=values, tags=(tag,))
            
    def detect_and_configure(self):
        """检测列并打开映射配置（用户主动点击）"""
        if not self.current_file:
            messagebox.showwarning("警告", "请先选择文件")
            return
            
        try:
            self.excel_columns = self.read_excel_headers(self.current_file, self.header_row)
            
            if not self.excel_columns:
                raise ValueError(f"在第 {self.header_row} 行未检测到列名")
                
            self.detected_cols_label.config(
                text=f"第{self.header_row}行检测到 {len(self.excel_columns)} 列: {', '.join(self.excel_columns[:3])}{'...' if len(self.excel_columns) > 3 else ''}",
                fg='#27ae60'
            )
            self.log(f"第{self.header_row}行检测到 {len(self.excel_columns)} 列")
            
            # 打开映射对话框
            self.open_mapping_dialog()
            
        except Exception as e:
            self.log(f"检测失败: {e}")
            messagebox.showerror("错误", f"读取文件失败: {e}\n\n请检查表头行设置是否正确")
            
    def read_excel_headers(self, file_path, header_row=1):
        """读取 Excel 表头"""
        if PANDAS_AVAILABLE:
            df = pd.read_excel(file_path, header=header_row - 1, nrows=0)
            return [str(col).strip() for col in df.columns if str(col).strip() and str(col).strip() != 'nan']
        elif OPENPYXL_AVAILABLE:
            wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
            ws = wb.active
            headers = [str(cell.value).strip() for cell in ws[header_row] if cell.value]
            wb.close()
            return headers
        else:
            raise ImportError("请安装 openpyxl 或 pandas")
            
    def open_mapping_dialog(self):
        """打开列映射对话框"""
        if not self.excel_columns:
            messagebox.showwarning("警告", "请先检测列")
            return
            
        dialog = ColumnMapperDialog(self.root, self.excel_columns, self.column_mapping, self.header_row)
        self.root.wait_window(dialog)
        
        result = dialog.get_result()
        if result:
            self.column_mapping = result
            self.update_mapping_preview()
            self.load_preview_data()
            self.mapping_status.config(text="已配置", fg='#27ae60')
            self.process_btn.config(state='normal')
            self.log(f"列映射已配置: {len(result)} 个字段")
        else:
            self.log("列映射已取消")
            
    def update_mapping_preview(self):
        for item in self.mapping_tree.get_children():
            self.mapping_tree.delete(item)
        if not self.column_mapping:
            return
        for std_col, excel_col in self.column_mapping.items():
            config = ColumnMapperDialog.STANDARD_COLUMNS.get(std_col, {})
            col_type = "必填" if config.get("required") else "可选"
            self.mapping_tree.insert('', 'end', values=(std_col, excel_col, col_type, "✓"))
            
    def load_preview_data(self):
        if not self.current_file or not self.column_mapping:
            return
        try:
            if PANDAS_AVAILABLE:
                df = pd.read_excel(self.current_file, header=self.header_row - 1, nrows=6)
                reverse_mapping = {v: k for k, v in self.column_mapping.items()}
                df = df.rename(columns=reverse_mapping)
                display_cols = [col for col in self.column_mapping.keys() if col in df.columns]
                if not display_cols:
                    return
                df_display = df[display_cols].head(5)
                self.preview_tree['columns'] = display_cols
                for col in display_cols:
                    self.preview_tree.heading(col, text=col)
                    self.preview_tree.column(col, width=100, anchor='center')
                for item in self.preview_tree.get_children():
                    self.preview_tree.delete(item)
                for _, row in df_display.iterrows():
                    values = [str(row.get(col, ''))[:20] for col in display_cols]
                    self.preview_tree.insert('', 'end', values=values)
        except Exception as e:
            self.log(f"预览加载失败: {e}")
            
    def save_preset(self):
        if not self.column_mapping:
            messagebox.showwarning("警告", "请先配置映射")
            return
        import json
        preset = {"description": f"表头第{self.header_row}行", "header_row": self.header_row, "mapping": self.column_mapping}
        file_path = filedialog.asksaveasfilename(defaultextension=".json", filetypes=[("JSON 文件", "*.json")])
        if file_path:
            with open(file_path, 'w', encoding='utf-8') as f:
                json.dump(preset, f, ensure_ascii=False, indent=2)
            self.log(f"预设已保存: {file_path}")
            
    def load_preset(self):
        import json
        file_path = filedialog.askopenfilename(filetypes=[("JSON 文件", "*.json")])
        if file_path:
            try:
                with open(file_path, 'r', encoding='utf-8') as f:
                    preset = json.load(f)
                self.column_mapping = preset.get("mapping", {})
                saved_header_row = preset.get("header_row", 1)
                self.set_header_row(saved_header_row)
                self.update_mapping_preview()
                self.mapping_status.config(text="已加载预设", fg='#27ae60')
                self.process_btn.config(state='normal')
                self.log(f"预设已加载: {file_path}")
                if self.current_file:
                    self.load_preview_data()
            except Exception as e:
                messagebox.showerror("错误", f"加载预设失败: {e}")
                
    def process_file(self):
        if not self.current_file or not self.column_mapping:
            messagebox.showwarning("警告", "请先配置文件和列映射")
            return
        try:
            backup_path = self.create_backup(self.current_file)
            self.log(f"✓ 备份创建成功")
            if PANDAS_AVAILABLE:
                df = pd.read_excel(self.current_file, header=self.header_row - 1)
                reverse_mapping = {v: k for k, v in self.column_mapping.items()}
                df_renamed = df.rename(columns=reverse_mapping)
                self.clean_data(df_renamed)
                output_path = Path(self.current_file).parent / f"已处理_{Path(self.current_file).name}"
                df_renamed.to_excel(output_path, index=False)
                self.log(f"✓ 处理完成: {output_path}")
                messagebox.showinfo("成功", f"处理完成！\n\n表头位置: 第{self.header_row}行\n备份: {backup_path.name}\n输出: {output_path.name}\n行数: {len(df_renamed)}")
        except Exception as e:
            self.log(f"✗ 处理失败: {e}")
            messagebox.showerror("错误", f"处理失败: {e}")
            
    def create_backup(self, file_path):
        path = Path(file_path)
        backup = path.parent / f"BOM自动处理_{path.name}"
        shutil.copy2(file_path, backup)
        os.chmod(backup, stat.S_IWRITE | stat.S_IREAD)
        return backup
        
    def clean_data(self, df):
        df.dropna(how='all', inplace=True)
        if '用量' in df.columns:
            df['用量'] = pd.to_numeric(df['用量'], errors='coerce').fillna(0)
        if '物料编码' in df.columns:
            df.dropna(subset=['物料编码'], inplace=True)


def main():
    root = tk.Tk()
    app = BOMToolGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()