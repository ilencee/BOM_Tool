# -*- coding: utf-8 -*-
"""只读: ①16 对账户不一致匹配的详情 ②账本里支付宝/花呗/微信钱包却无回单的 25 条, 查原始回单
③联合匹配里账户为空的账本行数量"""
import os, sys, csv, glob
from collections import defaultdict
from datetime import datetime, timedelta

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
import fastbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIST = os.path.join(BASE, '清单')

# ---------- 1. 账户不一致 ----------
print('=== 账户不一致的 16 对 ===')
for r in csv.DictReader(open(os.path.join(LIST, '联合核对_匹配明细.csv'), encoding='utf-8-sig')):
    if r['账户一致'] != '不一致':
        continue
    print('%s %s %s %8s %-12s | 回单:%s | 账本:%s %s %s | 同分=%s' % (
        r['平台'], r['回单日期'], r['回单时间'], r['金额'], r['付款方式'],
        r['回单对方'][:14], r['账本时间'], r['账本账户'],
        r['账本备注'][:16], r['同分']))

# ---------- 2. 空账户匹配 ----------
rows = fastbook.read_sheet(os.path.join(BASE, '数据', '账本.xlsx'), 'Records',
                           keep_names=['账户'])
h = [('' if x is None else str(x)) for x in rows[0]]
ia = h.index('账户')
empty = sum(1 for r in rows[1:] if len(r) > ia and not str(r[ia] or '').strip())
print('\n账本空账户总数:', empty)
pairs = list(csv.DictReader(open(os.path.join(LIST, '联合核对_匹配明细.csv'), encoding='utf-8-sig')))
print('其中已被平台匹配到的空账户行:', sum(1 for r in pairs if not r['账本账户'].strip()))

# ---------- 3. 无回单的支付宝/花呗/微信钱包行 ----------
print('\n=== 账户=支付宝/花呗/微信钱包 但无回单的行, 查原始回单同额±3天 ===')
bills = []
for fn in sorted(glob.glob(os.path.join(BASE, '回单', '支付宝', '*.csv'))):
    raw = list(csv.reader(open(fn, encoding='gbk', newline='')))
    hi = next((i for i, r in enumerate(raw) if r and r[0].strip() == '交易时间'), None)
    for r in raw[hi + 1:]:
        if len(r) < 9 or not r[0].strip():
            continue
        s = r[0].strip().replace('/', '-')
        try:
            d = datetime.strptime(s[:16], '%Y-%m-%d %H:%M').strftime('%Y-%m-%d')
        except ValueError:
            continue
        try:
            a = round(float(r[6].replace(',', '')), 2)
        except ValueError:
            continue
        bills.append(dict(src='支付宝', d=d, a=a, io=r[5], st=r[8], peer=r[2][:14],
                          pay=r[7], desc=r[4][:20]))
for fn in sorted(os.listdir(os.path.join(BASE, '回单', '微信'))):
    if not fn.endswith('.xlsx'):
        continue
    wr = fastbook.read_sheet(os.path.join(BASE, '回单', '微信', fn), 'Sheet1', cache=False)
    hi = next((i for i, r in enumerate(wr) if r and str(r[0]).strip() == '交易时间'), None)
    if hi is None:
        continue
    hd = [('' if x is None else str(x)) for x in wr[hi]]
    iw = {n: hd.index(n) for n in ['交易时间', '交易对方', '收/支', '金额(元)', '支付方式',
                                   '当前状态'] if n in hd}
    for r in wr[hi + 1:]:
        if not r or iw['收/支'] >= len(r):
            continue
        v = r[iw['交易时间']]
        if hasattr(v, 'strftime'):
            d = v.strftime('%Y-%m-%d')
        elif isinstance(v, (int, float)):
            d = (datetime(1899, 12, 30) + timedelta(days=float(v))).strftime('%Y-%m-%d')
        else:
            d = str(v)[:10].replace('/', '-')
        try:
            a = round(float(str(r[iw['金额(元)']]).replace('¥', '').strip()), 2)
        except ValueError:
            continue
        bills.append(dict(src='微信', d=d, a=a, io=str(r[iw['收/支']]),
                          st=str(r[iw['当前状态']]), peer=str(r[iw['交易对方']])[:14],
                          pay=str(r[iw['支付方式']]), desc=''))

byd = defaultdict(list)
for b in bills:
    byd[b['a']].append(b)

unm = [r for r in csv.DictReader(open(os.path.join(LIST, '联合核对_账本未匹配.csv'),
                                      encoding='utf-8-sig'))
       if r['账户'] in ('支付宝', '蚂蚁花呗', '微信钱包')]
for r in unm:
    a = round(float(r['金额']), 2)
    d0 = datetime.strptime(r['日期'], '%Y-%m-%d')
    near = [b for b in byd.get(a, [])
            if abs((datetime.strptime(b['d'], '%Y-%m-%d') - d0).days) <= 3]
    print('\n账本 %s %s %8.2f %-4s %s | %s' % (r['日期'], r['时间'], a, r['收支'],
                                            r['账户'], r['备注'][:24]))
    if not near:
        print('   回单同额±3天: 无')
    for b in near[:6]:
        print('   %s %s %s %8.2f %-4s %-8s | %s | %s | %s' % (
            b['src'], b['d'], '-', b['a'], b['io'], b['st'][:8], b['peer'], b['pay'], b['desc']))
