# -*- coding: utf-8 -*-
"""微信回单里有没有抖音行 + 支付宝回单列名确认"""
import sys, glob
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
import openpyxl
out = []
for p in sorted(glob.glob('回单/微信/*.xlsx')):
    wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    hits = [r for r in rows if r and any('抖音' in str(c) for c in r if c)]
    out.append('%s: 总行 %d, 含抖音 %d' % (p, len(rows), len(hits)))
    for r in hits[:8]:
        out.append('   %s' % [str(c)[:18] if c is not None else '' for c in r[:8]])
    wb.close()
# 支付宝表头
for p in sorted(glob.glob('回单/支付宝/*.csv'))[:1]:
    for i, line in enumerate(open(p, encoding='gbk', newline='')):
        if line.startswith('交易时间'):
            out.append('支付宝表头: %s' % line.strip())
            break
open('清单/_dy_img/_wx.txt', 'w', encoding='utf-8').write('\n'.join(out) + '\n')
print('\n'.join(out))
