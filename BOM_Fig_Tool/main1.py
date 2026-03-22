'''
Author: ilencee 862491025@qq.com
Date: 2026-03-17 21:57:33
LastEditors: ilencee 862491025@qq.com
LastEditTime: 2026-03-21 16:39:46
FilePath: \BOM_Fig_Tool\main1.py
Description: 

Copyright (c) 2026 by ${git_name_email}, All Rights Reserved. 
'''
import openpyxl
from openpyxl.utils import column_index_from_string
import re
import process
import psutil
from openpyxl.styles import Alignment
FILE_PATH = r"C:\Users\86249\Desktop\小天鹅3D位移模块BOM-E1.0.xlsx"
HEADER_ROW,READ_COL, WRITE_COL, START_ROW, END_ROW = 5,"G", "U", 6, 100

# 设置文件处理范围
#Header_Row:表头行号
#START_ROW: 开始行号
#END_ROW: 结束行号
#START_COL: 开始列号
#END_ROW: 读取列号
#WRITE_COL: 写入列号

try:
    wb = openpyxl.load_workbook(FILE_PATH)
except PermissionError:
    print(f"文件被占用，尝试强制关闭...")
    process.close_excel_file(FILE_PATH)
    wb = openpyxl.load_workbook(FILE_PATH)
#ws = wb['BOM表']指定工作表名为BOM表
ws = wb.active
r_idx = column_index_from_string(READ_COL)
w_idx = column_index_from_string(WRITE_COL)







COLUMN_MAP = {
    '序号': 'A',
    '位号': 'J', 
    '型号': 'C',
    '描述': 'F',
    '规格': 'G',
    '封装': 'F',
    '数量': 'K',
    '备注': 'I',
}

# 预转换为数字索引，避免重复计算
COL = {k: column_index_from_string(v) for k, v in COLUMN_MAP.items()}


replace_map = str.maketrans({
    '，': ' ',
    ',': ' ',
    '/': ' ',
    '\\': ' ',
    '、': ' ',
    '％': '%',
})

# 定义处理函数字典
COMPONENT_HANDLERS = {
    "电阻": process.pinjie_dianzu,
    "电容": process.pinjie_dianrong,
    # 后续添加其他类型直接在这里扩展
    # "电感": process.pinjie_diangan,
    # "二极管": process.pinjie_erjiguan,
}
def load_layer_dict(zb_path, sheet_name='ZB'):
    """加载位号-层级映射字典"""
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
    return lookup_dict


def classify_weihao(weihao_str, layer_dict):
    """
    分类位号为顶层和底层
    
    参数:
        weihao_str: 英文逗号连接的位号字符串
        layer_dict: 位号-层级映射字典
    
    返回:
        (top_str, bot_str, count): 顶层位号字符串, 底层位号字符串, 总数量
    """
    if not weihao_str or str(weihao_str).strip() == '':
        return "", "", 0
    
    # 分割位号
    items = [item.strip().upper() for item in str(weihao_str).split(',') if item.strip()]
    
    # 去重
    seen = set()
    unique_items = []
    for item in items:
        if item not in seen:
            seen.add(item)
            unique_items.append(item)
    
    # 分类
    top_items = []
    bot_items = []
    
    for item in unique_items:
        layer = layer_dict.get(item, "MISSING")
        if layer in ["TOP", "T"]:
            top_items.append(item)
        elif layer in ["BOTTOM", "B", "BOT"]:
            bot_items.append(item)
    
    top_str = ",".join(top_items) if top_items else ""
    bot_str = ",".join(bot_items) if bot_items else ""
    
    return top_str, bot_str, len(unique_items)


ZB_PATH = r'C:\Users\86249\Desktop\ZB.xlsx'
layer_dict = load_layer_dict(ZB_PATH)
# 遍历指定范围内的每一行
for row in range(START_ROW, END_ROW + 1):
    
    source_cell = ws.cell(row=row, column=COL['规格'])
    shuxing_cell = ws.cell(row=row, column=COL['描述'])
    weihao_cell = ws.cell(row=row, column=COL['位号'])
    shuliang_cell = ws.cell(row=row, column=COL['数量'])
    
    original_value = source_cell.value
    a = shuxing_cell.value
    weihao = weihao_cell.value
    shulaing = shuliang_cell.value
    shuliang_str = str(shulaing).strip()
    
    if original_value is None:
        continue
    
    # 一次性替换所有字符
    cleaned_value = str(original_value).translate(replace_map)
    result = cleaned_value
    
    #################处理函数#############
    handler = None
    for key, func in COMPONENT_HANDLERS.items():
        if key in a:
            handler = func
            break

    if handler:
        result = handler(cleaned_value)
    else:
        result = cleaned_value
    ####################################
    
    # 写入规格结果
    target_cell = ws.cell(row=row, column=w_idx)
    target_cell.value = result
    
    # 处理位号：分类顶层/底层
    weihao=process.weihaoRutiqu(weihao)[0]
    top_str, bot_str, pro_shuliang = classify_weihao(weihao, layer_dict)
    
    # 写入顶层位号（w_idx+1列）
    target_cell_top = ws.cell(row=row, column=w_idx + 3)
    target_cell_top.value = top_str
    
    # 写入底层位号（w_idx+2列）
    target_cell_bot = ws.cell(row=row, column=w_idx + 4)
    target_cell_bot.value = bot_str
    
    # 数量校验
    pro_shuliang_str = str(pro_shuliang).strip()
    
    if shuliang_str and shuliang_str != 'None' and pro_shuliang_str:
        try:
            shuliang_int = int(shuliang_str)
            pro_shuliang_int = int(pro_shuliang_str)
            if pro_shuliang_int != shuliang_int:
                print(f"{row}行数量不一致")
        except ValueError:
            pass

process.set_range_font(ws, START_ROW, END_ROW, 1, 22)

process.enable_filter(ws, header_row=5)


wb.save(FILE_PATH.replace('.xlsx', '_done.xlsx'))
print("完成！")