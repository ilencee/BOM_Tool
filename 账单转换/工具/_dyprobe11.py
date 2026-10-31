# -*- coding: utf-8 -*-
import csv, sys
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
rows = list(csv.reader(open('清单/核对_已匹配_抖音_20250101-20260930.csv', encoding='utf-8-sig')))
print('matched rows:', len(rows) - 1)
for r in rows[1:]:
    pay, bacc = r[4], r[8]
    # replicate acc_of
    def acc_of(p):
        if '建设银行' in (p or ''): return '建设银行'
        if '招商银行' in (p or ''): return '招商银行'
        if '抖音月付' in (p or ''): return '抖音月付'
        if '抖音零钱' in (p or ''): return '抖音零钱'
        return None
    e = acc_of(pay)
    flag = ''
    if e and e != bacc and bacc in ('建设银行','招商银行','支付宝','微信钱包','现金','蚂蚁花呗','抖音月付','抖音零钱'):
        flag = '-> 校正为 ' + e
    print('%s %s %-22s 账本=%s %s' % (r[0], r[2], pay, bacc, flag))
