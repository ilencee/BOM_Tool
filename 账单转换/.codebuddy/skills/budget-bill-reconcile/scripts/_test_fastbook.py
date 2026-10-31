# -*- coding: utf-8 -*-
r"""fastbook 重写后的正确性 + 速度自测:
1) 缓存 vs 不缓存: 所有 sheet 逐格一致
2) keep_names 投影 vs 手工投影: 一致
3) 与 openpyxl(reference) 逐格对比 Records 全表
4) 冷/热缓存耗时
"""
import os, sys, time, shutil, zipfile
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
TOOLS = r'd:\86249\Desktop\账单转换\工具'
sys.path.insert(0, TOOLS)
BOOK = r'd:\86249\Desktop\账单转换\数据\账本.xlsx'
import fastbook

CACHE = os.path.join(TOOLS, '_cache')
shutil.rmtree(CACHE, ignore_errors=True)     # 冷启动

z = zipfile.ZipFile(BOOK)
sheets = [sh.get('name') for sh in __import__('lxml.etree', fromlist=['etree']).fromstring(
    z.read('xl/workbook.xml')).iter(fastbook._SHEET)]
z.close()
print('sheets:', len(sheets))

t = time.perf_counter()
cold = {s: fastbook.read_sheet(BOOK, s) for s in sheets}
t_cold = time.perf_counter() - t
t = time.perf_counter()
warm = {s: fastbook.read_sheet(BOOK, s) for s in sheets}
t_warm = time.perf_counter() - t
print('冷读全部 sheet %.3fs | 热读(缓存) %.3fs | 提速 %.1fx' % (t_cold, t_warm, t_cold / max(t_warm, 1e-9)))

bad = 0
for s in sheets:
    a = fastbook.read_sheet(BOOK, s, cache=False)
    b = fastbook.read_sheet(BOOK, s, cache=False)      # 两次直读自比
    c = warm[s]
    if a != c or a != b:
        print('  [不一致]', s); bad += 1
print('① 缓存 vs 不缓存:', 'OK' if not bad else 'FAIL %d' % bad)

# ② keep_names 投影
K = ['日期', '金额', '账户', '账户名', '备注']
shutil.rmtree(CACHE, ignore_errors=True)
t = time.perf_counter(); fastbook.read_sheet(BOOK, 'Records', keep_names=K); t_c = time.perf_counter() - t
t = time.perf_counter(); fastbook.read_sheet(BOOK, 'Records', keep_names=K); t_w = time.perf_counter() - t
print('   keep_names(5列) 冷读 %.3fs | 热读 %.3fs' % (t_c, t_w))
full = fastbook.read_sheet(BOOK, 'Records')
h = [('' if x is None else str(x)) for x in full[0]]
idx = [h.index(k) for k in K if k in h]
manual = [full[0]] + [[(v if i in idx else None) for i, v in enumerate(r)] for r in full[1:]]
proj = fastbook.read_sheet(BOOK, 'Records', keep_names=K)
print('② keep_names 投影:', 'OK' if proj == manual else 'FAIL')

# ③ openpyxl 作为独立参照
import openpyxl
wb = openpyxl.load_workbook(BOOK, read_only=True, data_only=True)
orows = [list(r) for r in wb['Records'].iter_rows(values_only=True)]
wb.close()
frows = [list(r) for r in full]
n = max(len(orows), len(frows))
diff = 0
for i in range(n):
    a = orows[i] if i < len(orows) else []
    b = frows[i] if i < len(frows) else []
    # openpyxl 行宽=53, fastbook 行宽=该行最后一个单元格; 先补 None 到同宽, 再把 None 视作 ''
    w = max(len(a), len(b))
    a = ['' if v is None else v for v in list(a) + [None] * (w - len(a))]
    b = ['' if v is None else v for v in list(b) + [None] * (w - len(b))]
    if a != b:
        diff += 1
        if diff <= 3:
            print('   行%d 差异: openpyxl=%s ... fastbook=%s ...' % (i + 1, a[:8], b[:8]))
print('③ vs openpyxl Records %d 行: %s' % (n, 'OK' if diff == 0 else 'FAIL %d 行' % diff))
