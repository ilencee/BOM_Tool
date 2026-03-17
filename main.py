'''
Author: ilencee 862491025@qq.com
Date: 2026-03-14 23:38:58
LastEditors: ilencee 862491025@qq.com
LastEditTime: 2026-03-15 20:49:09
FilePath: \BOM_Tool\main.py
Description: 

Copyright (c) 2026 by ${git_name_email}, All Rights Reserved. 
'''
import pandas as pd
from pathlib import Path
import shutil
import re
import string
from types import SimpleNamespace
import material_s
import  process



#path = input("请输入BOM文件绝对路径：")
path=r"C:\Users\86249\Desktop\Github\BOM_Tool\TEST\BOM自动处理_小天鹅3D位移模块BOM-E1.0.xlsx"
a=process.Read_FILE(path)
print(a.read_value(8,'G'))
process.Read_FILE.write_dict(a,8,{'G':'1'})




