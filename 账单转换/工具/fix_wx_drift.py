# -*- coding: utf-8 -*-
"""修复微信历史段「日期漂移」: 7 笔补录行与账本邻近同额行合并成一条。

规则(逐笔, 双向唯一才动):
  - 邻行未被任何平台配对、账户不是支付宝/花呗/现金、金额相等、日期差<=3 天
  - 邻行日期/时间改成微信回单的日期/时间, 账户按微信支付方式, 备注为空则填微信备注
  - 删除对应的 wxhis* 补录行(行号重排), 记录数 -1/笔

用法: set "APPLY=1" && python fix_wx_drift.py   # 默认只打印计划
"""
import os, sys, csv, re, zipfile, shutil, glob
from datetime import datetime, timedelta
from collections import defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
from lxml import etree
import fastbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA, LIST = os.path.join(BASE, '数据'), os.path.join(BASE, '清单')
BOOK = os.environ.get('BUDGET_BOOK') or os.path.join(DATA, '账本.xlsx')
APPLY = os.environ.get('APPLY') == '1'
DETAIL = os.path.join(LIST, '待办_微信历史_疑似日期漂移_明细.csv')

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
C = {'分类': 1, '子分类': 2, '金额': 4, '账户': 5, '日期': 7, '时间': 8, '备注': 10,
     '收支': 11, 'source_uid': 12, 'account_id': 22, 'account_name': 23,
     'occurred_at_utc': 28, 'modified_at_utc': 50}
ACC_ID = {'招商银行': '927667971113877504___defaultOwner__',
          '建设银行': '1055220970240868373___defaultOwner__',
          '蚂蚁花呗': '927668583914274816___defaultOwner__',
          '支付宝': '585902493062397952___defaultOwner__',
          '微信钱包': '604682006843883520___defaultOwner__',
          '现金': '702584528652206080___defaultOwner__'}
NOW = datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.000Z')


def col_letter(i):
    s = ''
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def set_existing(row_el, col, value, kind='s'):
    letter = col_letter(col)
    target = next((c for c in row_el.findall('{%s}c' % NS)
                   if re.fullmatch(letter + r'\d+', c.get('r') or '')), None)
    if target is None:
        target = etree.SubElement(row_el, '{%s}c' % NS)
        target.set('r', '%s%d' % (letter, int(row_el.get('r'))))
        cells = row_el.findall('{%s}c' % NS)
        for cc in sorted(cells, key=lambda cc: len(re.match(r'([A-Z]+)', cc.get('r')).group(1))):
            row_el.append(cc)
    for ch in list(target):
        target.remove(ch)
    target.attrib.pop('t', None)
    if value is None or value == '':
        return
    if kind == 's':
        target.set('t', 'inlineStr')
        t = etree.SubElement(etree.SubElement(target, '{%s}is' % NS), '{%s}t' % NS)
        t.text = str(value)
    elif kind == 'n':
        etree.SubElement(target, '{%s}v' % NS).text = str(value)


# ---------- 读账本 ----------
COLS = ['日期', '时间', '金额', '收支', '账户', '备注', '分类', '子分类', 'source_uid']
rows = fastbook.read_sheet(BOOK, 'Records', keep_names=COLS)
h = [('' if x is None else str(x)) for x in rows[0]]
ix = {n: h.index(n) for n in COLS if n in h}


def g(r, n):
    i = ix.get(n)
    return '' if i is None or i >= len(r) or r[i] is None else str(r[i])


byuid, rn_of = {}, {}
for rn, r in enumerate(rows[1:], start=2):
    u = g(r, 'source_uid')
    if u:
        byuid[u] = r
        rn_of[u] = rn

matched = set()
for f in [os.path.join(LIST, '核对_已匹配_微信_全量.csv')] + \
        glob.glob(os.path.join(LIST, '核对_已匹配_支付宝*.csv')) + \
        glob.glob(os.path.join(LIST, '核对_已匹配_抖音*.csv')):
    for row in csv.DictReader(open(f, encoding='utf-8-sig')):
        if row.get('账本uid'):
            matched.add(row['账本uid'])

plan = []
for x in csv.DictReader(open(DETAIL, encoding='utf-8-sig')):
    if x['风险'] != '高':
        continue
    nu, ou = x['补录uid'], x['邻近uid']
    if nu not in byuid or ou not in byuid:
        print('跳过(找不到行):', nu, ou)
        continue
    nrow, orow = byuid[nu], byuid[ou]
    amt = round(float(g(nrow, '金额')), 2)
    d1 = datetime.strptime(g(nrow, '日期'), '%Y-%m-%d')
    d2 = datetime.strptime(g(orow, '日期'), '%Y-%m-%d')
    if abs((d1 - d2).days) > 3 or abs(round(float(g(orow, '金额')), 2) - amt) > 0.001:
        print('跳过(条件不符):', nu, ou)
        continue
    if ou in matched:
        print('跳过(邻行已被平台配对):', ou)
        continue
    if g(orow, '账户') in ('支付宝', '蚂蚁花呗', '现金'):
        print('跳过(邻行是其他渠道):', ou)
        continue
    acc = g(nrow, '账户') or '微信钱包'
    new_note = g(orow, '备注').strip()
    note = new_note if new_note not in ('', '-', '/') else g(nrow, '备注').strip()
    plan.append(dict(补录uid=nu, 邻uid=ou, 金额=amt, 旧日期=g(orow, '日期'),
                     旧时间=g(orow, '时间'), 新日期=g(nrow, '日期'), 新时间=g(nrow, '时间'),
                     旧账户=g(orow, '账户') or '(空)', 新账户=acc,
                     旧备注=new_note or '-', 新备注=note[:40]))

print('计划合并 %d 笔:' % len(plan))
for p in plan:
    print('  %s %8.2f  %s %s %s -> %s %s %s | %s' % (
        p['旧日期'], p['金额'], p['旧时间'], p['旧账户'], p['旧备注'][:12], p['新日期'],
        p['新时间'], p['新账户'], p['新备注'][:16]))
valid_cnt = sum(1 for r in rows[1:] if g(r, '日期'))
print('合并后记录数: %d -> %d' % (valid_cnt, valid_cnt - len(plan)))
if not APPLY:
    print('\n(未写账本; 确认后: set "APPLY=1" && python fix_wx_drift.py)')
    sys.exit(0)

# ---------- 写账本 ----------
bak = os.path.join(DATA, '账本.xlsx.bak_微信漂移_%s' % datetime.now().strftime('%Y%m%d_%H%M%S'))
shutil.copy2(BOOK, bak)
print('备份 ->', os.path.basename(bak))

z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
root1 = etree.fromstring(z.read('xl/worksheets/sheet1.xml'))
sd = root.find('{%s}sheetData' % NS)
row_by_rn = {int(el.get('r')): el for el in sd.findall('{%s}row' % NS)}

log = []
for p in plan:
    el = row_by_rn[rn_of[p['邻uid']]]
    set_existing(el, C['日期'], p['新日期'])
    set_existing(el, C['时间'], p['新时间'][:8])
    set_existing(el, C['账户'], p['新账户'])
    set_existing(el, C['account_id'], ACC_ID.get(p['新账户'], ''))
    set_existing(el, C['account_name'], p['新账户'])
    if p['旧备注'] in ('', '-'):
        set_existing(el, C['备注'], p['新备注'])
    utc = (datetime.strptime(p['新日期'] + ' ' + p['新时间'][:8], '%Y-%m-%d %H:%M:%S')
           - timedelta(hours=8)).strftime('%Y-%m-%dT%H:%M:%S.000Z')
    set_existing(el, C['occurred_at_utc'], utc)
    set_existing(el, C['modified_at_utc'], NOW)
    log.append(['日期漂移合并', p['邻uid'], p['新日期'], '日期/时间/账户',
                '%s %s %s' % (p['旧日期'], p['旧时间'], p['旧账户']),
                '%s %s %s' % (p['新日期'], p['新时间'], p['新账户'])])
    log.append(['删除重复补录', p['补录uid'], p['新日期'], '删除', p['旧日期'], '-'])

del_rns = {rn_of[p['补录uid']] for p in plan}
removed = 0
for el in list(sd.findall('{%s}row' % NS)):
    if int(el.get('r')) in del_rns:
        sd.remove(el)
        removed += 1
assert removed == len(del_rns), '删除数量不一致: %d != %d' % (removed, len(del_rns))

for i, el in enumerate(sd.findall('{%s}row' % NS), start=1):
    el.set('r', str(i))
    for c in el.findall('{%s}c' % NS):
        m = re.match(r'([A-Z]+)\d+$', c.get('r') or '')
        if m:
            c.set('r', '%s%d' % (m.group(1), i))
dim = root.find('{%s}dimension' % NS)
if dim is not None:
    dim.set('ref', 'A1:BA%d' % len(sd.findall('{%s}row' % NS)))

new_count = valid_cnt - len(del_rns)
for el in root1.find('{%s}sheetData' % NS).findall('{%s}row' % NS):
    cells = el.findall('{%s}c' % NS)
    for j, c in enumerate(cells):
        tt = c.find('{%s}is/{%s}t' % (NS, NS))
        vv = c.find('{%s}v' % NS)
        if ((tt.text if tt is not None else None) or (vv.text if vv is not None else None)) == 'records_count' \
                and j + 1 < len(cells):
            nv = cells[j + 1].find('{%s}v' % NS)
            if nv is not None:
                nv.text = str(new_count)

z.close()
fastbook.save_xlsx(BOOK, {
    'xl/worksheets/sheet1.xml': etree.tostring(root1, xml_declaration=True,
                                               encoding='UTF-8', standalone=True),
    'xl/worksheets/sheet2.xml': etree.tostring(root, xml_declaration=True,
                                               encoding='UTF-8', standalone=True),
})
print('已合并 %d 笔, 删除补录 %d 行, 记录数 -> %d' % (len(plan), removed, new_count))

with open(os.path.join(LIST, '改动日志_微信历史.csv'), 'a', newline='', encoding='utf-8-sig') as f:
    cw = csv.writer(f)
    cw.writerows(log)
print('日志已追加 %d 条 -> 清单\\改动日志_微信历史.csv' % len(log))

z = zipfile.ZipFile(BOOK)
print('zip 完整:', z.testzip() is None)
z.close()
after = fastbook.read_sheet(BOOK, 'Records', keep_names=['日期'], cache=False)
print('复读记录数:', len(after) - 1)
