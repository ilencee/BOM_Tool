# -*- coding: utf-8 -*-
"""查看账户表 + 一条完整支出记录/收入记录的字段模板"""
import openpyxl
BASE = r'd:\86249\Desktop\账单转换'
wb = openpyxl.load_workbook(BASE + r'\数据\Budget_final_2024H2起.xlsx', read_only=True, data_only=True)
out = []
out.append('=== Accounts 表 ===')
for r in wb['Accounts'].iter_rows(values_only=True):
    if r and r[0]:
        out.append('  %s' % str(r[:6]))
out.append('')
out.append('=== 一条支出记录全字段 ===')
ws = wb['Records']
it = ws.iter_rows(values_only=True)
h = list(next(it))
for row in it:
    if row and row[7] is not None and row[11] == '支出':
        for k, v in zip(h, row):
            out.append('  %-24s = %r' % (k, v))
        break
out.append('')
out.append('=== 一条收入记录全字段 ===')
it2 = wb['Records'].iter_rows(values_only=True)
next(it2)
for row in it2:
    if row and row[7] is not None and row[11] == '收入':
        for k, v in zip(h, row):
            if v is not None:
                out.append('  %-24s = %r' % (k, v))
        break
wb.close()
open(BASE + r'\_tpl.txt', 'w', encoding='utf-8').write('\n'.join(out))
print('done')
