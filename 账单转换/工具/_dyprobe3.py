# -*- coding: utf-8 -*-
"""支付宝回单里「交易对方」含抖音的笔数(按年) —— 回答'有的可能用支付宝'"""
import csv, glob, sys
from collections import Counter
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
out, cnt, det = [], Counter(), []
for p in sorted(glob.glob('回单/支付宝/*.csv')):
    for r in csv.reader(open(p, encoding='gbk', newline='')):
        if len(r) > 9 and '抖音' in (r[2] + r[6] + r[7]):
            cnt[r[0][:4]] += 1
            det.append((r[0], r[2], r[3], r[6], r[7][:16]))
out.append('支付宝回单中「交易对方/商品」含抖音的笔数(按年): %s' % dict(cnt))
out.append('2025 年以后的:')
for x in det:
    if x[0] >= '2025':
        out.append('  %s %s %s %s %s' % x)
open('清单/_dy_img/_ali2.txt', 'w', encoding='utf-8').write('\n'.join(out) + '\n')
print('\n'.join(out))
