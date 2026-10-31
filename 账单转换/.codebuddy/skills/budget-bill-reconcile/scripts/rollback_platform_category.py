# -*- coding: utf-8 -*-
r"""按 清单\改动日志_平台分类.csv 把「平台分类基准」改过的一级分类原样回滚（默认只算不写）。

背景: 支付宝「交易分类」对第三方平台/个人收钱码不可靠——美团外卖被标成"文化休闲"、
小吃摊被标成"酒店旅游"、iCloud 被标成"文化休闲"，照搬会把餐饮误改成娱乐休闲。

用法:
    python rollback_platform_category.py            # 只算, 写 清单\回滚_平台分类.csv
    set APPLY=1 && python rollback_platform_category.py   # 真写(先备份)
"""
import os, sys, csv, shutil, time, zipfile
from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
import fastbook


def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d


BASE = os.environ.get('BUDGET_BASE') or _base_dir()
DATA, LIST = os.path.join(BASE, '数据'), os.path.join(BASE, '清单')
REAL = os.path.join(DATA, '账本.xlsx')
BOOK = os.environ.get('BUDGET_BOOK') or REAL
LOGIN = os.path.join(LIST, '改动日志_平台分类.csv')
OUT = os.path.join(LIST, '回滚_平台分类.csv')
APPLY = os.environ.get('APPLY') == '1'
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
U = '{%s}' % NS
COLIDX = {'分类': 1, '子分类': 2, 'category_id': 17, 'category_name': 18,
          'subcategory_id': 19, 'subcategory_name': 20}


def colname(i):
    s, i = '', i + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


COLS = ['分类', '子分类', 'category_id', 'category_name', 'subcategory_id', 'subcategory_name',
        'source_uid', '日期', '金额']
rows = fastbook.read_sheet(BOOK, 'Records', keep_names=COLS)
hdr = rows[0]
ix = {n: hdr.index(n) for n in COLS}


def g(r, n):
    i = ix.get(n)
    return '' if i is None or i >= len(r) or r[i] is None else str(r[i])


tax, uid_row = {}, {}
for i, r in enumerate(rows[1:]):
    if not g(r, '日期'):
        continue
    key = (g(r, '分类'), g(r, '子分类'))
    if g(r, 'category_id') and key not in tax:
        tax[key] = (g(r, 'category_id'), g(r, 'category_name'),
                    g(r, 'subcategory_id'), g(r, 'subcategory_name'))
    uid_row[g(r, 'source_uid')] = (i + 2, r)

# 人工已定的 uid 一律不动（决定_分类修正.csv / 已定_分类_人工.csv）
MANUAL = set()
for fn in ('决定_分类修正.csv', '已定_分类_人工.csv'):
    p = os.path.join(LIST, fn)
    if os.path.exists(p):
        with open(p, encoding='utf-8-sig') as f:
            MANUAL |= {(r.get('source_uid') or '').strip() for r in csv.DictReader(f)}
MANUAL.discard('')

# 每个 uid 只取日志里第一条(即平台改写前的原值)
orig, seen = {}, set()
for r in csv.DictReader(open(LOGIN, encoding='utf-8-sig')):
    uid = r['source_uid']
    if uid in seen or uid in MANUAL:
        continue
    seen.add(uid)
    if r['旧分类'] != r['新分类']:
        orig[uid] = (r['日期'], r['金额'], r['旧分类'], r['旧子分类'], r['新分类'])

# 账本里已无该组合时的兜底(取 App 分类树里的真实 id)
FALLBACK = {
    ('固定支出', 'icloud'): ('729130333173186560___defaultOwner__', '固定支出',
                             '1055217688042799104___defaultOwner__', 'icloud'),
    ('住房物业', '宽带网络'): ('728349999494070272___defaultOwner__', '住房物业',
                               '1075166872195825664___defaultOwner__', '宽带网络'),
    ('通讯', '手机话费'): ('', '通讯', '', '手机话费'),
}
for k, v in FALLBACK.items():
    tax.setdefault(k, v)

targets = []
for uid, (d, a, oc, os_, nc) in orig.items():
    hit = uid_row.get(uid)
    if not hit:
        continue
    rn, r = hit
    cur1, cur2 = g(r, '分类'), g(r, '子分类')
    if (cur1, cur2) == (oc, os_):
        continue
    if (oc, os_) not in tax:
        print('  跳过(分类组合不存在):', uid, oc, os_)
        continue
    targets.append(dict(rn=rn, uid=uid, d=d, a=a, nc=oc, ns=os_,
                        cur1=cur1, cur2=cur2, tax=tax[(oc, os_)]))

print('待回滚 %d 条' % len(targets))
with open(OUT, 'w', newline='', encoding='utf-8-sig') as f:
    w = csv.writer(f)
    w.writerow(['日期', '金额', 'source_uid', '当时分类', '当时子分类', '回滚分类', '回滚子分类'])
    for t in targets:
        w.writerow([t['d'], t['a'], t['uid'], t['cur1'], t['cur2'], t['nc'], t['ns']])
print('明细 ->', OUT)
if not APPLY or not targets:
    sys.exit(0)

z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
z.close()
sd = root.find(U + 'sheetData')
rowsx = {int(x.get('r')): x for x in sd.findall(U + 'row')}
for t in targets:
    rowx = rowsx[t['rn']]
    vals = dict(zip(COLS[:6], (t['nc'], t['ns'], *t['tax'])))
    for key, val in vals.items():
        ref = '%s%d' % (colname(COLIDX[key]), t['rn'])
        c = rowx.find('%sc[@r="%s"]' % (U, ref))
        if c is None:
            c = etree.SubElement(rowx, U + 'c')
            c.set('r', ref)
        for ch in list(c):
            c.remove(ch)
        if val:
            c.set('t', 'inlineStr')
            isx = etree.SubElement(c, U + 'is')
            etree.SubElement(isx, U + 't').text = val
        else:
            c.attrib.pop('t', None)

bak = os.path.join(DATA, '账本.xlsx.bak_回滚平台分类_%s' % time.strftime('%Y%m%d_%H%M%S'))
if BOOK == REAL:
    shutil.copy2(BOOK, bak)
    print('备份 ->', bak)
fastbook.save_xlsx(BOOK, {'xl/worksheets/sheet2.xml': etree.tostring(
    root, xml_declaration=True, encoding='UTF-8', standalone=True)})
z = zipfile.ZipFile(BOOK)
print('zip 完整:', z.testzip() is None)
z.close()
print('已回滚 %d 条' % len(targets))
