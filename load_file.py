import pandas as pd
from pathlib import Path
import shutil
import re
import string
from types import SimpleNamespace
import material_s
# 1. 获取当前脚本的绝对路径并构建原始文件路径 和备份文件路径
def LoadFile(file_path):
    """传入绝对路径"""

    file_path = Path(file_path)  # 转换为 Path 对象

    backup_file = file_path.parent / f"BOM自动处理_{file_path.name}"

    shutil.copy2(file_path, backup_file)

    print(f"已创建保护副本：{backup_file}")
    return  backup_file
"""
current_path = Path(__file__).resolve()
original_file_path = current_path.parent / "TEST" / "小天鹅3D位移模块BOM-E1.0.xlsx"
backup_file = original_file_path.parent / f"BOM自动处理_{original_file_path.name}"
shutil.copy2(original_file_path, backup_file)
#print(f"已创建保护副本：{backup_file}")
"""
backup_file=LoadFile(r"C:\Users\86249\Desktop\Github\BOM_Tool\TEST\BOM自动处理_小天鹅3D位移模块BOM-E1.0.xlsx")



def load_file(file_path):
    """
    Load a file and return its contents as a pandas DataFrame.

    Parameters:
    file_path (str): The path to the file to be loaded.

    Returns:
    pd.DataFrame: The contents of the file as a DataFrame.
    """
    try:
        df = pd.read_excel(file_path)
        print(f"File '{file_path}' 加载成功")
        return df
    except Exception as e:
        print(f"An error occurred while loading the file: {e}")
        return None


load_file(backup_file)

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
df = pd.read_excel(backup_file,header=None)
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

def get_excel_value(row_num, col_letter):
    """
    row_num: Excel 里的行号 (如 5)
    col_letter: Excel 里的列标 (如 'D')
    """
    # 行索引 = 行号 - 1
    # 列索引 = 字典映射
    return df.iloc[row_num-1, col_map[col_letter.upper()]]

# --- 验证你的需求 ---
# 读取第 5 行，D 列
value = get_excel_value(9,'G')
print(f"对应 Pandas 内部索引为：iloc[{5-1}, {col_map['D']}]")
print(f"单元格内容为: {value}")



for i, letter in enumerate(string.ascii_uppercase):
    globals()[letter] = i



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
analyzer = BOMSpecManager_First(df)
#result = analyzer.process_row(7)
analyzer.format_capacitor(9, get_excel_value(9, 'G'))
a=material_s.CapacitorSpecManager(1)
print(a.volt)