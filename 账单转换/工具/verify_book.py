# -*- coding: utf-8 -*-
"""写后校验: zip完整性 / 结构自洽 / 记录数 / 名称-ID一致性 / 抽样(只读)。

默认走快路径(压缩包 CRC + 工作簿声明与实体 sheet 对账, ~0.05s);
`set DEEP=1` 时额外用 openpyxl 打开一遍(另一套独立实现, 慢 ~0.8s)。
"""
import os, re, sys, zipfile, csv
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import fastbook

BOOK = os.environ.get('BUDGET_BOOK') or os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))), '数据', '账本.xlsx')
print('文件:', BOOK)
z = zipfile.ZipFile(BOOK)
print('zip testzip is None :', z.testzip() is None)
names = set(z.namelist())
wbxml = z.read('xl/workbook.xml').decode('utf-8')
declared = re.findall(r'<sheet[^>]*\bname="([^"]+)"', wbxml)
parts = [n for n in names if re.fullmatch(r'xl/worksheets/sheet\d+\.xml', n)]
print('workbook.xml 声明 sheet %d 个 / 实体 sheet 文件 %d 个 : %s' % (
    len(declared), len(parts), 'OK' if len(declared) == len(parts) else '不一致!'))
if os.environ.get('DEEP') == '1':
    import openpyxl
    wb = openpyxl.load_workbook(BOOK, read_only=True)
    print('openpyxl(DEEP) sheets:', wb.sheetnames, '| 维度行数:', wb['Records'].max_row - 1)
    wb.close()
z.close()

_KEEP = ['分类', 'category_name', '子分类', 'subcategory_name', '账户', 'account_name',
         'account_id', '日期', '时间', 'source_uid', '金额']
rows = fastbook.read_sheet(BOOK, 'Records', keep_names=_KEEP)
h = [('' if x is None else str(x)) for x in rows[0]]
ix = {k: h.index(v) for k, v in
      {'c': '分类', 'cn': 'category_name', 's': '子分类', 'sn': 'subcategory_name',
       'acc': '账户', 'an': 'account_name', 'ai': 'account_id', 'd': '日期', 't': '时间',
       'u': 'source_uid', 'a': '金额'}.items()}
n = sum(1 for r in rows[1:] if r and ix['d'] < len(r) and r[ix['d']] is not None)
print('有效记录数:', n)


def g(row, i):
    return (str(row[i]) if i < len(row) and row[i] is not None else '')


bad = []
for row in rows[1:]:
    if not row or not g(row, ix['d']):
        continue
    if g(row, ix['c']) and g(row, ix['cn']) and g(row, ix['c']) != g(row, ix['cn']):
        bad.append(('category', g(row, ix['u']), g(row, ix['c']), g(row, ix['cn'])))
    if g(row, ix['s']) and g(row, ix['sn']) and g(row, ix['s']) != g(row, ix['sn']):
        bad.append(('subcategory', g(row, ix['u']), g(row, ix['s']), g(row, ix['sn'])))
    if g(row, ix['acc']) and g(row, ix['an']) and g(row, ix['acc']) != g(row, ix['an']):
        bad.append(('account', g(row, ix['u']), g(row, ix['acc']), g(row, ix['an'])))
    if g(row, ix['acc']) and not g(row, ix['ai']):
        bad.append(('account_id缺失', g(row, ix['u']), g(row, ix['acc']), ''))
print('名称/ID 不一致:', len(bad))
for x in bad[:15]:
    print('   ', x)

print('--- 抽样(账本最后 3 行) ---')
for row in rows[-3:]:
    if not row:
        continue
    print('  %s %s %s %s/%s 账户=%s(%s) io=%s' % (
        g(row, ix['u']), g(row, ix['d']), g(row, ix['t']), g(row, ix['c']), g(row, ix['s']),
        g(row, ix['acc']), g(row, ix['ai'])[:12], ''))

print('--- 抽样(改过的行, 取改动日志前几条) ---')
LOG = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), '清单', '改动日志_二次核对.csv')
logr = list(csv.DictReader(open(LOG, encoding='utf-8-sig')))
idx = {g(r, ix['u']): r for r in rows[1:] if r and g(r, ix['d'])}
for lr in logr[:3] + [x for x in logr if x['类型'] in ('一级分类更正', '补录', '微信时间归一')][:6]:
    r = idx.get(lr['source_uid'])
    if r is None:
        print('   %s -> 未找到! %s' % (lr['类型'], lr['source_uid']))
        continue
    print('   [%s] %s %s %s/%s 账户=%s | 日志: %s -> %s' % (
        lr['类型'], lr['source_uid'][:22], g(r, ix['d']), g(r, ix['c']), g(r, ix['s']),
        g(r, ix['acc']), lr['旧值'][:20], lr['新值'][:26]))
