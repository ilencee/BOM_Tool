'''
Author: ilencee 862491025@qq.com
Date: 2026-03-17 21:57:33
LastEditors: ilencee 862491025@qq.com
LastEditTime: 2026-03-17 23:24:10
FilePath: \BOM_Fig_Tool\main1.py
Description: 

Copyright (c) 2026 by ${git_name_email}, All Rights Reserved. 
'''
import openpyxl
from openpyxl.utils import column_index_from_string
import re
import process

FILE_PATH = r"C:\Users\86249\Desktop\小天鹅3D位移模块BOM-E1.0.xlsx"
READ_COL, WRITE_COL, START_ROW, END_ROW = "G", "U", 7, 100
wb = openpyxl.load_workbook(FILE_PATH)
#ws = wb['BOM表']指定工作表名为BOM表
ws = wb.active
r_idx = column_index_from_string(READ_COL)
w_idx = column_index_from_string(WRITE_COL)
replace_map = str.maketrans({
    '，': ' ',
    ',': ' ',
    '/': ' ',
    '\\': ' ',
    '、': ' ',
    '％': '%',
})
# 遍历指定范围内的每一行
for row in range(START_ROW, END_ROW + 1):
    
    source_cell = ws.cell(row=row, column=r_idx)
    original_value = source_cell.value
    
    if original_value is None:
        continue
    
    # 一次性替换所有字符
    cleaned_value = str(original_value).translate(replace_map)


    result=process.baifenhaotiqu(cleaned_value)#处理百分比
    result=process.dianzuRutiqu(result)
    result=process.convert_resistor(result)
    target_cell = ws.cell(row=row, column=w_idx)
    target_cell.value = result


process.set_range_font(ws, START_ROW, END_ROW, 1, 8)



wb.save(FILE_PATH.replace('.xlsx', '_done.xlsx'))
print("完成！")