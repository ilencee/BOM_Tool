# -*- coding: utf-8 -*-
"""两份流水是否互相重叠: 抖音支付流水 vs 支付宝回单(抖音生活服务商家行) 按 日期+分钟+金额 求交"""
import csv, glob, sys
from collections import Counter
sys.stdout.reconfigure(encoding='utf-8', errors='replace')

dy = []
for p in ['清单/回单_抖音_20250101-20250930.csv', '清单/回单_抖音_20251001-20260930.csv']:
    for r in csv.DictReader(open(p, encoding='utf-8-sig')):
        dt = r['交易时间']
        dy.append((dt[:10], dt[11:16], round(float(r['金额（元）']), 2), r['收/付款方式'], r['收支'], dt))

ali = []
for p in sorted(glob.glob('回单/支付宝/*.csv')):
    for r in csv.reader(open(p, encoding='gbk', newline='')):
        if len(r) > 9 and '抖音' in (r[2] + r[7]):
            d = r[0].replace('/', '-')[:10]
            ali.append((d, r[0].replace('/', '-')[11:16], round(float(r[6]), 2), r[7], r[1], r[0]))

out = []
ka = {(a[0], a[1], a[2]): a for a in ali}
ov = [d for d in dy if (d[0], d[1], d[2]) in ka]
out.append('抖音流水 %d 笔; 支付宝回单含抖音 %d 笔; 按 日期+分钟+金额 重叠 %d 笔' % (len(dy), len(ali), len(ov)))
out.append('')
out.append('重叠明细 (抖音行 <-> 支付宝行):')
for d in sorted(ov):
    a = ka[(d[0], d[1], d[2])]
    out.append('  DY %s %s %6.2f %-14s %s | ALI %s %s %6.2f %-22s %s' % (
        d[0], d[1], d[2], d[3][:14], d[4], a[0], a[1], a[2], a[3][:22], a[4]))
out.append('')
out.append('支付宝侧抖音行按年: %s' % dict(Counter(a[0][:4] for a in ali)))
out.append('支付宝侧抖音行中被抖音流水覆盖的(按年): %s' % dict(Counter(a[0][:4] for a in ov)))
open('清单/_dy_img/_ov.txt', 'w', encoding='utf-8').write('\n'.join(out) + '\n')
print('\n'.join(out))
