# -*- coding: utf-8 -*-
r"""
生成 App 标准导入文件(模板格式): 9列 Records + _BudgetTemplate 标记页
数据源: 数据\账本_历史_秒级去重_2625条.xlsx(分类修正+秒级去重后的 2625 条)
日期过滤: 只导入 2024-07-01 及以后的数据(以前的数据保留在源文件中)
字段类型与模板示例一致(全字符串)
退款记录: 模板无收支列, 会按分类导入, 单独导出待手工处理清单
"""
import os, csv
import openpyxl

def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d
BASE = os.environ.get('BUDGET_BASE') or _base_dir()
DATA = os.path.join(BASE, '数据')
LIST = os.path.join(BASE, '清单')
SRC = os.path.join(DATA, '账本_历史_秒级去重_2625条.xlsx')
TPL = os.path.join(BASE, '账本导入模板.xlsx')
DST = os.path.join(BASE, '账本导入_生成.xlsx')
CUTOFF = '2024-07-01'          # 只导入此日期及以后

# 1. 读取修正后的数据(9个字段), 按日期过滤
wb = openpyxl.load_workbook(SRC, read_only=True, data_only=True)
ws = wb['Records']
it = ws.iter_rows(values_only=True)
h = list(next(it))
idx = {k: h.index(v) for k, v in
       {'cat': '分类', 'sub': '子分类', 'cur': '货币', 'amt': '金额', 'acc': '账户',
        'rec': '记录人', 'd': '日期', 't': '时间', 'n': '备注', 'io': '收支', 'u': 'source_uid'}.items()}
rows, skipped, refunds = [], 0, []
for row in it:
    if not row or row[idx['d']] is None:
        continue
    d = str(row[idx['d']])
    if d < CUTOFF:
        skipped += 1
        continue
    if row[idx['io']] == '退款':
        refunds.append([d, str(row[idx['amt']]), row[idx['cat']],
                        str(row[idx['n']] or '')[:60], row[idx['u']]])
    rows.append([
        str(row[idx['cat']] or ''),
        str(row[idx['sub']] or '') if row[idx['sub']] else None,
        str(row[idx['cur']] or 'CNY'),
        str(row[idx['amt']] if row[idx['amt']] is not None else ''),
        str(row[idx['acc']]) if row[idx['acc']] else None,
        str(row[idx['rec']]) if row[idx['rec']] else None,
        d,
        str(row[idx['t']]) if row[idx['t']] else None,
        str(row[idx['n']]) if row[idx['n']] else None,
    ])
wb.close()
print('读取 %d 条(>=%s), 跳过早期数据 %d 条(保留在源文件)' % (len(rows), CUTOFF, skipped))

# 2. 以模板为基础生成导入文件(保留 _BudgetTemplate 标记页)
twb = openpyxl.load_workbook(TPL)
tws = twb['Records']
if tws.max_row >= 2:
    tws.delete_rows(2, tws.max_row - 1)      # 删除示例行, 保留表头
for r in rows:
    tws.append(r)
twb.save(DST)
print('已生成:', DST)

# 3. 退款记录待手工处理清单
with open(os.path.join(LIST, '待办_退款记录.csv'), 'w', newline='', encoding='utf-8-sig') as f:
    w = csv.writer(f)
    w.writerow(['日期', '金额', '分类', '备注', 'source_uid'])
    w.writerows(refunds)
print('退款记录 %d 条 -> 清单\\待办_退款记录.csv' % len(refunds))

# 4. 验证
vwb = openpyxl.load_workbook(DST, read_only=True, data_only=True)
vws = vwb['Records']
vh = [c.value for c in next(vws.iter_rows(min_row=1, max_row=1))]
n = sum(1 for r in vws.iter_rows(min_row=2) if r and r[6] is not None)
tpl_man = {r[0]: r[1] for r in vwb['_BudgetTemplate'].iter_rows(values_only=True) if r and r[0]}
vwb.close()
assert vh == ['分类', '子类别', '货币', '金额', '账户', '记录人', '日期', '时间', '备注'], vh
assert n == len(rows), (n, len(rows))
assert tpl_man.get('format_id') == 'com.budget.import-template'
print('验证通过: %d 行, 表头/标记页正确' % n)
