import pandas as pd
from pathlib import Path
import shutil
import re
import string
from types import SimpleNamespace
import material_s
import  load_file



path = input("请输入BOM文件绝对路径：")
path=r"C:\Users\86249\Desktop\Github\BOM_Tool\TEST\BOM自动处理_小天鹅3D位移模块BOM-E1.0.xlsx"
Pending_BOM=load_file.LoadFile(path)


