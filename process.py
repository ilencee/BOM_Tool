import pandas as pd
from pathlib import Path
import shutil
import re
import string
from types import SimpleNamespace
import material_s
# 1. 获取当前脚本的绝对路径并构建原始文件路径 和备份文件路径
def LoadFile(file_path)-> Path:
    """传入绝对路径"""

    file_path = Path(file_path)  # 转换为 Path 对象

    backup_file = file_path.parent / f"BOM自动处理_{file_path.name}"

    shutil.copy2(file_path, backup_file)

    #print(f"已创建保护副本：{backup_file}")
    try:
        df = pd.read_excel(file_path)
        print(f"File '{file_path}' 加载成功")
        return df
    except Exception as e:
        print(f"An error occurred while loading the file: {e}")
        return None


def standardize_columns(self):
        """统一不同规格 BOM 的列名"""
        mapping = {
            '客户物料料号': 'Customer_PN',
            '规格': 'Specification',
            '物料描述': 'Material_Description',
            '位号': 'Position_Number',
            '用量': 'Quantity',
            '底数': 'Base_Quantity',
            'PN': 'Customer_PN',
            '封装': 'Package',
            '品牌1': 'Brand',
            '品牌1料号': 'Brand_PN',
            '品牌2': 'Brand_2',
            '品牌2料号': 'Brand_2_PN',
            '品牌3': 'Brand_3',
            '品牌3料号': 'Brand_3_PN',

        }
        self.df.rename(columns=mapping, inplace=True)



# 参数说明：
# skiprows=5: 跳过前 5 行（即从第 6 行开始读）
# usecols="D:T": 只读取 D 列到 T 列的数据
#df = pd.read_excel(backup_file, skiprows=0, usecols="D:T")
#df = pd.read_excel(backup_file,header=None)
# 处理“直到空白行”：
# Pandas 读取时会读到文件末尾。如果想遇到全空行就停止，可以使用 dropna
# how='all' 表示只有整行都是空的才删除
#df = df.dropna(how='all').reset_index(drop=True)



#字典映射
class BOMProcessor:
    def __init__(self, file_path):
        self.file_path = file_path
        self.df = None
        # 定义一套标准的内部字段名（这就是你的接口标准）
        self.standard_fields = [
            'Customer_PN', 'Specification', 'Package', 
            'Designator', 'Quantity', 'Brand_1', 'Brand_1_PN'
        ]
        self.standard_data={}

    def bind_column(self, standard_name, excel_column_name):
        """
        这就是你的手动选择接口：
        standard_name: 程序内部统一的名字（如 'Spec'）
        excel_column_name: 你手动选中的 Excel 里的真实列名
        """
        if excel_column_name in self.df.columns:
            self.standard_data[standard_name] = self.df[excel_column_name]
            print(f"绑定成功：标准属性 [{standard_name}] <--- 对应 Excel 列 [{excel_column_name}]")
        else:
            print(f"错误：Excel里没找到 [{excel_column_name}] 这一列")

    def load_and_standardize(self, column_map):
        """
        接口方法：接收一个外部传入的列名映射关系
        column_map 格式: {'Excel实际列名': '标准字段名'}
        """
        # 1. 读取原始数据
        self.df = pd.read_excel(self.file_path, skiprows=5)


class Material_properties :
    def __init__(self, df):
        self.df = df


# 2. 定义字母转数字的字典 (A->0, B->1 ...)
col_map = {c: i for i, c in enumerate("ABCDEFGHIJKLMNOPQRSTUVWXYZ")}

def get_excel_value(df,row_num, col_letter):
    """
    row_num: Excel 里的行号 (如 5)
    col_letter: Excel 里的列标 (如 'D')
    """
    # 行索引 = 行号 - 1
    # 列索引 = 字典映射
    return df.iloc[row_num-1, col_map[col_letter.upper()]]

# --- 验证你的需求 ---
# 读取第 5 行，D 列
#value = get_excel_value(9,'G')
#print(f"对应 Pandas 内部索引为：iloc[{5-1}, {col_map['D']}]")
#print(f"单元格内容为: {value}")



#for i, letter in enumerate(string.ascii_uppercase):
#    globals()[letter] = i



    def extract_capacitor_specs(self, row_num):
        """提取电容规格：容值、耐压、材质等"""
        spec = str(self.df.iloc[row_num - 1, G])  # G列规格
        # 示例正则：匹配 10uF, 100nF, 22pF
        value = re.search(r'([0-9.]+ ?[uUnNpPfF]+)', spec)
        print(f"电容规格提取结果: {value.group(1) if value else '未匹配到容值'}")
        print(value)
        # 匹配耐压 50V, 16V, 100V
        volt = re.search(r'([0-9]+V)', spec)
        return {
            "行号": row_num,
            "类别": "电容",
            "容值": value.group(1) if value else "未知",
            "耐压": volt.group(1) if volt else "未知",
            "原始": spec
        }



class BOMSpecManager_First:
    def __init__(self, df):
        self.df = df

    def process_row(self, row_num):
        """主入口：先判断，再选择整理规格"""
        # 1. 提取原始数据（F列属性，G列规格）
        item_type = str(self.df.iloc[row_num - 1, F])
        item_spec = str(self.df.iloc[row_num - 1, G])

        # 2. 判断物料大类
        if "电阻" in item_type:
            return self.format_resistor(row_num, item_spec)
        elif "电容" in item_type:
            return self.format_capacitor(row_num, item_spec)
        else:
            return {"行号": row_num, "状态": "跳过", "原因": "非电阻电容类物料"}

    def format_resistor(self, row_num, spec):
        """电阻整理规格：重点在于阻值、精度、功率"""
        # 示例正则：匹配 10K, 4.7R, 1M 等
        value = re.search(r'([0-9.]+ ?[RKkMmΩ])', spec)
        # 匹配 1%, 5%, 0.1%
        tol = re.search(r'([0-9.]+%)', spec)
        
        return {
            "行号": row_num,
            "类别": "电阻",
            "阻值": value.group(1) if value else "未知",
            "精度": tol.group(1) if tol else "未知",
            "原始": spec
        }

    def format_capacitor(self, row_num, spec):
        """电容整理规格：重点在于容值、耐压、材质"""
        # 示例正则：匹配 10uF, 100nF, 22pF
        value = re.search(r'([0-9.]+ ?[uUnNpPfF]+)', spec)
        print(f"电容规格提取结果: {value.group(1) if value else '未匹配到容值'}")
        print(value)
        # 匹配耐压 50V, 16V, 100V
        volt = re.search(r'([0-9]+V)', spec)
        return {
            "行号": row_num,
            "类别": "电容",
            "容值": value.group(1) if value else "未知",
            "耐压": volt.group(1) if volt else "未知",
            "原始": spec
        }

# --- 模拟执行 ---
#analyzer = BOMSpecManager_First(df)
#result = analyzer.process_row(7)
#analyzer.format_capacitor(9, get_excel_value(9, 'G'))
#a=material_s.CapacitorSpecManager(1)
#print(a.volt)



import pandas as pd



class Read_FILE:
    def __init__(self, file_path):
        self.file_path = file_path
        self._df = None          # 使用私有属性，避免外部直接修改
        self._loaded = False     # 标记是否已加载
        
        # 列字母转索引的映射（不变，放这里没问题）
        self.col_map = {c: i for i, c in enumerate("ABCDEFGHIJKLMNOPQRSTUVWXYZ")}
    
    @property
    def df(self):
        """惰性加载：第一次访问时才读取文件，之后直接用缓存"""
        if not self._loaded:
            self._load_file()
        return self._df
    
    def _load_file(self):
        """实际加载文件的方法（只执行一次）"""
        try:
            self._df = pd.read_excel(self.file_path, header=None)
            self._loaded = True
            print(f"✅ 文件已加载: {self.file_path}")
        except Exception as e:
            raise FileNotFoundError(f"无法读取文件 {self.file_path}: {e}")
        
    def close(self):
        """手动释放内存"""
        self._df = None      # 删除数据
        self._loaded = False # 标记为未加载
        gc.collect()         # 强制回收
        print("✅ 内存已释放")
    
    def reload(self):
        """强制重新加载文件（文件更新后调用）"""
        self._loaded = False
        self._df = None
        print("🔄 已标记为需重新加载")
    
    def read_value(self, row_num, column_letter):
        """
        读取指定单元格的值
        用法: instance.read_value(7, 'F')
        """
        try:
            col_index = self.col_map[column_letter.upper()]
            # 通过 property 自动处理加载逻辑
            return self.df.iloc[row_num - 1, col_index]
        except KeyError:
            return f"列号错误: {column_letter}（只支持 A-Z）"
        except IndexError:
            return f"行列越界: 行{row_num}, 列{column_letter}"
        except Exception as e:
            return f"读取错误: {e}"
    
    def read_range(self, start_row, start_col, end_row, end_col):
        """
        批量读取区域（更高效，减少多次 iloc 调用）
        """
        try:
            sc = self.col_map[start_col.upper()]
            ec = self.col_map[end_col.upper()] + 1  # +1 因为切片是左闭右开
            return self.df.iloc[start_row-1:end_row, sc:ec]
        except Exception as e:
            return f"区域读取错误: {e}"
        

    def write_dicts(self, start_row, dict_list, auto_save=True):
        """
        从指定行开始，批量写入字典列表
        
        参数:
            start_row: 起始行号（1-based）
            dict_list: 字典列表，key 为标准字段名
                      例如: [{'Customer_PN': 'PN001', 'Quantity': 100}, ...]
            auto_save: 是否立即保存
        
        返回:
            实际写入的行数
        """
        if not dict_list:
            return 0
        
        wb = load_workbook(self.file_path)
        ws = wb.active
        
        current_row = start_row
        
        for data_dict in dict_list:
            for field_name, value in data_dict.items():
                # 字段名转列字母
                col_letter = self.field_col_map.get(field_name)
                if col_letter:
                    col_idx = self.col_map[col_letter] + 1  # openpyxl 是 1-based
                    ws.cell(row=current_row, column=col_idx, value=value)
            current_row += 1
        
        # 更新内存数据
        self._df = pd.read_excel(self.file_path, header=None)
        
        if auto_save:
            wb.save(self.file_path)
            print(f"✅ 已保存: 第 {start_row} 行起，写入 {len(dict_list)} 行")
        
        wb.close()
        return len(dict_list)
    
    # ========== 快捷：写入单行 ==========
    def write_dict(self, row_num, data_dict, auto_save=True):
        """在指定行写入单个字典"""
        return self.write_dicts(row_num, [data_dict], auto_save)
    
    # ========== 限制行数版本 ==========
    def write_dicts_limit(self, start_row, dict_list, max_rows, auto_save=True):
        """从指定行开始，最多写入 max_rows 行"""
        limited_list = dict_list[:max_rows] if max_rows else dict_list
        return self.write_dicts(start_row, limited_list, auto_save)



