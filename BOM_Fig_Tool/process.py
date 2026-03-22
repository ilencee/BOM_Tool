import re
import psutil
import subprocess
import time
def baifenhaotiqu(text):
    """
    提取百分数-精度
    """
    value = re.search(r'\d+\.?\d*[%％]', text)
    if value:
        result = value.group()  # 提取匹配内容，例如 "10%"
    else: 
        result = text
    return result

def dianzuRutiqu(text):
    """
    提取电阻值（如10R, 4.7K, 100R, 10K, 1M, 0R, 000, 4.7k等）
    只提取，不转换处理
    """
    if not text:
        return text
    
    # 匹配电阻值：数字(可含小数点) + 单位(R,K,M,G) + 可选数字
    match = re.search(r'\b(\d+\.?\d*\s*[RKMGrkmg]\d*)\b', str(text))
    if match:
        # 去除中间空格
        return match.group(1).replace(' ', '').upper()
    
    # 匹配纯数字（可能是000或0R的简写）
    match = re.search(r'\b(0{2,3})\b', str(text))
    if match:
        return '0R'
    
    return text

import re
# 插件封装字典，按元器件种类分类
THT_PACKAGES = {
   '电阻': ['AXIAL-0.3', 'AXIAL-0.4', 'AXIAL-0.5', 'AXIAL-0.6', 'AXIAL-0.7', 'AXIAL-0.8', 
            'AXIAL-0.9', 'AXIAL-1.0', 'AXIAL-1.2', 'AXIAL-1.6', 'AXIAL-2.0',
            'VR-5', 'VR-10', 'RH', 'RJ'],
   '电容': ['RAD-0.1', 'RAD-0.2', 'RAD-0.3', 'RAD-0.4', 'RAD-0.5', 'RAD-0.6',
            'RB-5', 'RB-7.5', 'RB-10', 'RB-15', 'CAN', 'ELEC-RAD'],
   '二极管': ['DO-35', 'DO-41', 'DO-15', 'DO-27', 'DO-201', 'DIODE-0.4', 'DIODE-0.7'],
   '三极管': ['TO-92', 'TO-126', 'TO-220', 'TO-3', 'TO-18', 'TO-39', 'TO-46', 'TO-66'],
   '集成电路': ['DIP-8', 'DIP-14', 'DIP-16', 'DIP-20', 'DIP-24', 'DIP-28', 'DIP-32', 'DIP-40',
               'ZIP-15', 'ZIP-17', 'ZIP-19', 'ZIP-23', 'SIP-8', 'SIP-9', 'SIP-10'],
   '电感': ['AXIAL-0.3', 'AXIAL-0.4', 'AXIAL-0.5', 'RAD-0.1', 'RAD-0.2', 'RAD-0.3'],
   '晶振': ['HC-49', 'HC-49S', 'HC-49U', 'HC-49/US', 'DIP-14', 'DIP-8'],
   '连接器': ['SIP-2', 'SIP-3', 'SIP-4', 'SIP-5', 'SIP-6', 'DB9', 'DB15', 'DB25', 'DB37',
             'IDC-10', 'IDC-14', 'IDC-16', 'IDC-20', 'IDC-26', 'IDC-34', 'IDC-40',
             'HEADER-2', 'HEADER-3', 'HEADER-4', 'HEADER-5', 'HEADER-6', 'HEADER-8', 'HEADER-10'],
   '开关': ['SW-2', 'SW-3', 'SW-4', 'SW-5', 'SW-6', 'SW-8', 'SW-DIP-4', 'SW-DIP-8'],
   '继电器': ['DIP-4', 'DIP-6', 'DIP-8', 'DIP-14', 'DIP-16'],
   '变压器': ['EI-28', 'EI-35', 'EI-41', 'EI-48', 'EI-57', 'EE-13', 'EE-16', 'EE-19', 'EE-25'],
   '保险丝': ['FUSE', 'FUSE-5X20', 'FUSE-6X30'],
   '蜂鸣器': ['BUZZER', 'SPEAKER'],
   '电池': ['BAT-2', 'BAT-3', 'BAT-4', 'CR1220', 'CR2032', 'CR2450'],
   'LED': ['LED-3', 'LED-5', 'LED-8', 'LED-10'],
}
def get_mount_type(package, component_type=None):
   """
   判断安装方式
   参数:
       package: 封装名称
       component_type: 元器件种类（可选，用于精确匹配）
   返回:
       '人工插件' 或 'SMT'
   """
   if not package:
       return 'SMT'
   
   package_upper = package.upper().strip()
   
   # 如果提供了元器件种类，先在该种类中查找
   if component_type and component_type in THT_PACKAGES:
       for tht_pkg in THT_PACKAGES[component_type]:
           if package_upper == tht_pkg.upper():
               return '人工插件'
   
   # 否则遍历所有种类
   for pkg_list in THT_PACKAGES.values():
       for tht_pkg in pkg_list:
           if package_upper == tht_pkg.upper():
               return '人工插件'
   
   # 特殊判断：包含这些关键字的也是插件
   tht_keywords = ['DIP', 'AXIAL', 'RAD', 'TO-', 'SIP', 'ZIP', 'DB', 'HEADER', 
                   'VR-', 'CAN', 'ELEC-', 'EI-', 'EE-', 'FUSE', 'BUZZER', 'BAT-',
                   'HC-49', 'SW-', 'IDC-', 'RJ', 'RH']
   
   for keyword in tht_keywords:
       if keyword.upper() in package_upper:
           return '人工插件'
   
   return 'SMT'
def weihaoRutiqu(text):
    """
    提取位号（如U3, C3, R10等）
    支持单个位号或多个位号（逗号、顿号分隔）
    返回：(位号字符串, 数量)
    """
    if not text:
        return text, 0
    
    # 匹配位号格式：字母+数字
    pattern = r'[A-Za-z]+\d+'
    matches = re.findall(pattern, str(text))
    
    if not matches:
        return text, 0
    
    # 去重并保持顺序
    seen = set()
    unique_matches = []
    for m in matches:
        upper_m = m.upper()
        if upper_m not in seen:
            seen.add(upper_m)
            unique_matches.append(upper_m)
    
    # 位号字符串和数量
    weihao_str = ','.join(unique_matches)
    count = len(unique_matches)
    
    return weihao_str, count


def convert_resistor(value_str):
    """
    将电阻简写格式转换为标准欧姆表示
    
    输入: "0R", "4R7", "3K", "47k", "1M", "2k2", "1M5" 等
    输出: "0Ω", "4.7Ω", "3kΩ", "47kΩ", "1MΩ", "2.2kΩ", "1.5MΩ" 等
    """
    value_str = str(value_str).strip()
    
    # 匹配电阻格式: 数字 + R/r/k/K/m/M + 可选数字
    # 支持: 3K, 3k, 47k, 2k2, 4R7, 1M, 1M5 等
    match = re.match(r'^(\d+)([RrKkMm])(\d*)$', value_str)
    
    if not match:
        return value_str  # 不匹配，原样返回
    
    num1, unit, num2 = match.groups()
    unit = unit.upper()  # 统一转大写处理
    
    # 构建完整数字
    if num2:
        number = f"{num1}.{num2}"  # 4, R, 7 → "4.7"
    else:
        number = num1  # 3, K, "" → "3"
    
    # 转换单位 (统一小写k，大写R/M)
    unit_map = {
        'R': 'Ω',
        'K': 'kΩ',
        'M': 'MΩ'
    }
    
    full_unit = unit_map.get(unit, unit)
    
    # 去掉小数点后多余的零 (如 3.0kΩ → 3kΩ)
    if '.' in number:
        number = number.rstrip('0').rstrip('.')
    
    return f"{number}{full_unit}"



def dianrongRutiqu(text):
    """
    提取电容值（原始提取）
    """
    match = re.search(r'\d+\.?\d*\s*[pnuµum]F?', text, re.IGNORECASE)
    if match:
        result = match.group()
    else:
        match = re.search(r'\d{1,3}', text)
        if match:
            result = match.group()
        else:
            result = text
    return result


def pf_to_daima(pf_value):
    """
    将pF值转换为电容数字表示法（如100nF=100000pF→104）
    """
    if pf_value < 1000:
        return None  # 不足1nF，不能用数字法
    
    # 转换为科学计数法形式
    # 例如：100000pF = 10 * 10^4 → 104
    # 10000pF = 10 * 10^3 → 103
    # 1000pF = 10 * 10^2 → 102 或 1 * 10^3 → 102
    
    # 找到合适的指数
    for power in range(1, 10):
        base = pf_value / (10 ** power)
        if 1 <= base < 100:
            # 取前两位有效数字
            if base == int(base):
                return f"{int(base)}{power}"
            else:
                # 处理小数情况，如4.7uF=4700000pF → 475
                base_int = int(round(base))
                return f"{base_int}{power}"
    
    return None


def biaozhunhua_dianrong(text):
    """
    电容值标准化（修正版）
    规则：
    - 102及以上（≥1000pF）→ 转换为数字表示法（如104, 103, 102）
    - 100pF及以下（≤100pF）→ 保留pF单位
    """
    value = dianrongRutiqu(text)
    
    # 解析已有单位的情况
    match = re.match(r'(\d+\.?\d*)\s*([pnuµum])F?', value, re.IGNORECASE)
    if match:
        num = float(match.group(1))
        unit = match.group(2).lower()
        
        # 统一转换为pF
        unit_to_pf = {
            'p': 1,
            'n': 1000,
            'u': 1000000,
            'µ': 1000000,
            'm': 1000000000
        }
        pf_value = num * unit_to_pf.get(unit, 1)
        
        # 判断标准化方式
        if pf_value <= 100:  # 100pF及以下
            result = f"{int(pf_value)}pF" if pf_value == int(pf_value) else f"{pf_value}pF"
        else:  # >100pF，尝试转数字法
            daima = pf_to_daima(pf_value)
            if daima:
                result = daima
            else:
                # 转不了数字法的，保留nF单位
                nf_value = pf_value / 1000
                result = f"{int(nf_value)}nF" if nf_value == int(nf_value) else f"{nf_value:.2f}nF"
                result = result.rstrip('0').rstrip('.').replace('.00', '')
        
        return result
    
    # 处理纯数字（已经是数字法）
    if re.match(r'^\d{1,3}$', value):
        num = int(value)
        if num >= 102:  # 已经是数字法，保持原样
            return value
        else:  # 101及以下，视为pF
            return f"{num}pF"
    
    return value

def fengzhuangtiqu(text):
    """
    提取封装尺寸（如0603, 0805, 1206等）
    精确匹配常见贴片封装：0402, 0603, 0805, 1206, 1210, 1812, 2010, 2512
    """
    if not text:
        return text
    
    # 精确匹配标准封装代码
    match = re.search(r'\b(0402|0603|0805|1206|1210|1812|2010|2512)\b', str(text))
    if match:
        return match.group(1)
    
    return text


def wenduRutiqu(text):
    """
    提取温度特性参数（如NP0, C0G, X7R, X5R, Y5V等）
    """
    if not text:
        return text
    
    # 精确匹配常见温度特性代码（不区分大小写）
    temp_codes = r'NP0|NPO|C0G|X7R|X5R|Y5V|Z5U|X8R|X6S|X7S|U2J|U2K'
    
    match = re.search(rf'\b({temp_codes})\b', str(text), re.IGNORECASE)
    if match:
        # 统一返回大写格式（NP0而不是Npo或npo）
        return match.group(1).upper()
    
    return text

def dianyaRutiqu(text):
    """
    提取电压参数（如16V, 25V, 50V, 100V, 6.3V, 200V等）
    """
    if not text:
        return text
    
    # 匹配数字+V的电压格式（支持小数点）
    match = re.search(r'\b(\d+\.?\d*)\s*V\b', str(text), re.IGNORECASE)
    if match:
        voltage = match.group(1)
        # 去除多余小数（如16.0V→16V）
        if '.' in voltage:
            voltage = voltage.rstrip('0').rstrip('.')
        return f"{voltage}V"
    
    return text


def gonglvRutiqu(text):
    """
    提取电阻功率参数（如1/8W, 1/4W, 1/2W, 1W, 2W, 0.125W, 0.25W等）
    只返回功率值，无匹配则返回原值
    """
    if not text:
        return text
    
    # 匹配分数格式：1/8W, 1/4W, 1/2W, 1/16W等
    match = re.search(r'\b(1/\d+|1/\d{1,2})\s*W\b', str(text), re.IGNORECASE)
    if match:
        return match.group(0).upper()
    
    # 匹配小数格式：0.125W, 0.25W, 0.5W, 0.0625W等
    match = re.search(r'\b(0\.\d+)\s*W\b', str(text), re.IGNORECASE)
    if match:
        power = float(match.group(1))
        # 转换为常用分数表示（如0.125→1/8W）
        fraction_map = {
            0.0625: '1/16W',
            0.125: '1/8W',
            0.25: '1/4W',
            0.5: '1/2W',
            1.0: '1W',
        }
        if power in fraction_map:
            return fraction_map[power]
        return f"{match.group(1)}W"
    
    # 匹配整数格式：1W, 2W, 3W, 5W, 10W等
    match = re.search(r'\b(\d+)\s*W\b', str(text), re.IGNORECASE)
    if match:
        return f"{match.group(1)}W"
    
    return text

def compare_power(text, package):
    """
    对比提取的功率与封装标准功率
    常规功率返回空字符串，非常规功率返回功率值，无功率返回原值
    """
    if not text or not package:
        return text
    
    # 封装标准功率对照表
    standard_map = {
        '0402': None,
        '0603': '1/16W',
        '0805': '1/8W',
        '1206': '1/4W',
        '1210': '1/4W',
        '1812': '1/2W',
        '2010': '1/2W',
        '2512': '1W',
    }
    
    # 提取功率
    power = gonglvRutiqu(text)
    
    # 如果没提取到功率（返回的是原值），直接返回原值
    if power == text:
        return text
    
    # 获取标准功率
    standard = standard_map.get(package.upper())
    
    # 无标准功率或功率不等于标准功率，返回提取的功率
    if not standard or power != standard:
        return power
    
    # 常规功率，返回空
    return ""



def dianzuzonghe(text):
    "完整的电阻参数提取"
    #提取电阻阻值
    R_value=dianzuRutiqu(text)
    #提取封装尺寸
    R_size=fengzhuangtiqu(text)
    #精度
    R_accuracy=baifenhaotiqu(text)
    #功率提取
    R_power=compare_power(text,R_size)
    

def pinjie_dianzu(text):
    """
    拼接电阻参数：值 封装 精度 功率
    只拼接非空值，中间用空格分隔
    """
    # 提取各参数
    R_value = dianzuRutiqu(text)
    R_value = convert_resistor(R_value)
    R_size = fengzhuangtiqu(text)
    R_accuracy = baifenhaotiqu(text)
    R_power = compare_power(text, R_size)
    R_power=None
    
    # 收集非空值
    parts = []
    if R_value and R_value != text:
        parts.append(R_value)
    if R_size and R_size != text:
        parts.append(R_size)
    if R_accuracy and R_accuracy != text:
        parts.append(R_accuracy)
    if R_power and R_power != text and R_power != "":
        parts.append(R_power)
    
    # 用空格拼接
    return " ".join(parts) if parts else text

def pinjie_dianrong(text):
    """
    拼接电容参数：值 封装 温度特性 电压
    只拼接非空值，中间用空格分隔
    """
    # 提取各参数
    C_value = dianrongRutiqu(text)
    C_value = biaozhunhua_dianrong(C_value)
    C_size = fengzhuangtiqu(text)
    C_temp = wenduRutiqu(text)
    C_voltage = dianyaRutiqu(text)
    
    # 收集非空值
    parts = []
    if C_value and C_value != text:
        parts.append(C_value)
    if C_size and C_size != text:
        parts.append(C_size)
    if C_voltage and C_voltage != text:
        parts.append(C_voltage)
    if C_temp and C_temp != text:
        parts.append(C_temp)
    
    # 用空格拼接
    return " ".join(parts) if parts else text

import os
import subprocess

def close_excel_file(file_path):
    """
    强制关闭占用指定Excel文件的进程（Windows系统）
    """
    abs_path = os.path.abspath(file_path)
    
    # 先尝试关闭特定文件句柄（使用资源监视器命令）
    try:
        # 关闭所有Excel进程
        result = subprocess.run(['taskkill', '/F', '/IM', 'EXCEL.EXE'], 
                               capture_output=True, 
                               text=True,
                               check=False)
        print(f"关闭Excel结果: {result.returncode}")
        
        # 额外等待确保文件句柄释放
        time.sleep(2)
        
        # 强制垃圾回收，确保文件对象释放
        import gc
        gc.collect()
        
    except Exception as e:
        print(f"关闭Excel失败: {e}")



from openpyxl.styles import Font

def set_range_font(ws, start_row, end_row, start_col, end_col):
    """
    设置指定范围内单元格字体：
    - 中文：仿宋
    - 英文和数字：Times New Roman
    - 颜色：黑色
    
    参数:
        ws: 工作表对象
        start_row: 起始行
        end_row: 终止行
        start_col: 起始列
        end_col: 终止列
    """
    
    for row in range(start_row, end_row + 1):
        for col in range(start_col, end_col + 1):
            
            cell = ws.cell(row=row, column=col)
            value = str(cell.value) if cell.value else ""
            
            # 判断内容类型
            # 如果包含中文，用仿宋；纯英文数字用Times New Roman
            has_chinese = bool(re.search(r'[\u4e00-\u9fff]', value))
            
            if has_chinese:
                font_name = '仿宋'
            else:
                font_name = 'Times New Roman'
            
            font = Font(
                name=font_name,
                color='000000',
                size=11
            )
            
            cell.font = font

import openpyxl
from openpyxl.utils import column_index_from_string

def write_layer_items(ws, row, source_col_letter, top_col_letter, bot_col_letter, zb_path, sheet_name='Sheet1'):
    """
    提取顶层和底层位号并分别写入指定列
    
    参数:
        ws: 工作表对象
        row: 行号
        source_col_letter: 源位号列字母，如 'G'
        top_col_letter: 顶层位号写入列字母，如 'G'
        bot_col_letter: 底层位号写入列字母，如 'H'
        zb_path: ZB.xlsx 文件路径
        sheet_name: 工作表名称
    """
    # 字母转数字索引
    source_col = column_index_from_string(source_col_letter)
    top_col = column_index_from_string(top_col_letter)
    bot_col = column_index_from_string(bot_col_letter)
    
    # 读取源位号
    source_text = ws.cell(row=row, column=source_col).value
    
    if not source_text or str(source_text).strip() == '':
        ws.cell(row=row, column=top_col).value = ""
        ws.cell(row=row, column=bot_col).value = ""
        return
    
    # 分割位号
    items = [item.strip().upper() for item in str(source_text).split(',') if item.strip()]
    
    # 去重
    seen = set()
    unique_items = []
    for item in items:
        if item not in seen:
            seen.add(item)
            unique_items.append(item)
    
    # 加载ZB文件，构建查找字典
    wb_zb = openpyxl.load_workbook(zb_path, read_only=True, data_only=True)
    ws_zb = wb_zb[sheet_name]
    
    lookup_dict = {}
    for zb_row in ws_zb.iter_rows(min_row=1, values_only=True):
        if not zb_row[0]:
            continue
        
        d = str(zb_row[0]).strip().upper()
        layer = str(zb_row[1]).strip().upper() if zb_row[1] else "MISSING"
        lookup_dict[d] = layer
    
    wb_zb.close()
    
    # 分类位号
    top_items = []
    bot_items = []
    
    for item in unique_items:
        layer = lookup_dict.get(item, "MISSING")
        if layer in ["TOP", "T"]:
            top_items.append(item)
        elif layer in ["BOTTOM", "B", "BOT"]:
            bot_items.append(item)
    
    # 写入目标单元格
    ws.cell(row=row, column=top_col).value = ",".join(top_items) if top_items else ""
    ws.cell(row=row, column=bot_col).value = ",".join(bot_items) if bot_items else ""



import win32com.client

# 安装：pip install xlwings
import xlwings as xw

def auto_fit_with_xlwings(file_path):
    """使用xlwings调用Excel自动调整行高"""
    app = xw.App(visible=False)
    try:
        wb = app.books.open(file_path)
        for sheet in wb.sheets:
            sheet.autofit('rows')  # 自动调整行高
        wb.save()
        wb.close()
    finally:
        app.quit()


from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
def enable_filter(ws, header_row=1):
    """
    对标题行开启筛选模式
    
    参数:
        ws: 工作表对象
        header_row: 标题行号，默认第1行
    """
    # 获取使用区域
    max_row = ws.max_row
    max_col = ws.max_column
    
    # 设置筛选范围（标题行到最后一行）
    ws.auto_filter.ref = f"A{header_row}:{get_column_letter(max_col)}{max_row}"
    
    # 或者只对使用区域设置
    # ws.auto_filter.ref = ws.dimensions



