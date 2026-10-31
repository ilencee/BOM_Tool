# -*- coding: utf-8 -*-
import csv, glob, sys
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
out = []
hit = []
for p in sorted(glob.glob('回单/支付宝/*.csv')):
    for r in csv.reader(open(p, encoding='gbk', newline='')):
        if len(r) > 9:
            j = ''.join(r)
            if ('抖音' in j or '生活服务' in j or '基石泰来' in j or '抖极' in j):
                hit.append((p[-24:], r[0], r[2], r[6], r[7][:20]))
out.append('支付宝回单中含抖音特征的行数: %d' % len(hit))
for x in hit[:30]:
    out.append('  %s %s %s %s %s' % x)
out.append('')
# 抖音缺口里 App 无账户 / 退款的笔数
rows = list(csv.DictReader(open('清单/核对_平台有账本无_抖音_20250101-20260930.csv', encoding='utf-8-sig')))
c = {}
for r in rows:
    c[r['对应App账户']] = c.get(r['对应App账户'], 0) + 1
out.append('缺口 76 笔按对应账户: %s' % c)
out.append('缺口里 App 无账户的明细:')
for r in rows:
    if r['对应App账户'].startswith('(App') or r['对应App账户'] == '(按原支付渠道)':
        out.append('  %s %s %7.2f %-4s %-16s %s' % (
            r['日期'], r['时间'], float(r['金额']), r['收支'], r['收/付款方式'], r['交易对方']))
open('清单/_dy_img/_ali.txt', 'w', encoding='utf-8').write('\n'.join(out) + '\n')
print('\n'.join(out))
