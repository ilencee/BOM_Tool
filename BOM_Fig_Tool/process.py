import re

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

def  dianzuRutiqu(text):
    """
    提取电阻值
    """
    atch = re.search(r'\d+R\d*', text)
    if atch:
        result = atch.group()  # 提取匹配内容，例如 "10R"
    else: 
        result = text
    return result

import re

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



from openpyxl.styles import Font

def set_range_font(ws, start_row, end_row, start_col, end_col):
    """
    设置指定范围内单元格字体：
    - 中文：宋体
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
            
            # 创建字体对象
            # 注意：openpyxl 不支持一个单元格设置多种字体
            # 这里使用宋体作为基础字体，大多数系统会回退显示英文
            font = Font(
                name='宋体',           # 中文字体
                color='000000',       # 黑色 (RGB十六进制)
                size=11               # 默认字号，可自行调整
            )
            
            cell.font = font