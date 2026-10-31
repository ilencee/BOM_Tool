# -*- coding: utf-8 -*-
r"""按「同日+同分+同额」清理账本重复行（分级，默认只算不写）。

分级（只看 日期+时间到分+金额 相同的组）:
  safe    同收支 + 同账户 + 金额>0 + (备注相同 或 其一为空)  → 保留信息最全的一行
  likely  恰好 2 行 + 同收支 + 金额>0 + 一空账户一有账户 + 至少一行无备注
          （2024-12 那批：同一份支付宝流水被导入两次，一次没带账户）
  review  其余（不同账户但各自都有备注、0 元购、3 行以上）→ 只输出，不动

用法:
    python apply_dedupe.py                 # 只算: 打印计划 + 写 清单\待办_重复_分级.csv
    set APPLY=1 && python apply_dedupe.py  # 真删 safe + likely（先备份）
    set TIER=safe && set APPLY=1 && ...    # 只删 safe
写前备份 数据\账本.xlsx.bak_去重_<日期>; 删除后行号重排、dimension 与 _Manifest.records_count 同步。
"""
import os, re, sys, csv, shutil, zipfile, time
from collections import defaultdict
from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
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
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
U = '{%s}' % NS
APPLY = os.environ.get('APPLY') == '1'
TIERS = set((os.environ.get('TIER') or 'safe,likely').split(','))
# 保护名单: "2024-10-28:9.50,2024-11-01:12" —— 这些 (日期:金额) 的组一律不删。
# 典型: 账本时间记错导致两笔真实消费撞到同一分钟(2024-10-28 包子店 07:09 + 食堂 12:03 都记成 01:09)。
EXCLUDE = {x.strip() for x in (os.environ.get('EXCLUDE') or '').split(',') if x.strip()}
PLAN = os.path.join(LIST, '待办_重复_分级.csv')

COLS = ['日期', '时间', '金额', '收支', '账户', '分类', '子分类', '备注', 'source_uid']
rows = fastbook.read_sheet(BOOK, 'Records', keep_names=COLS)
hdr = rows[0]
ix = {n: hdr.index(n) for n in COLS if n in hdr}


def g(r, n):
    i = ix.get(n)
    return '' if i is None or i >= len(r) or r[i] is None else str(r[i])


def money(r):
    try:
        return round(float(g(r, '金额') or 0), 2)
    except ValueError:
        return 0.0


def minute(r):
    m = re.match(r'(\d{1,2}):(\d{2})', g(r, '时间'))
    return '%02d:%s' % (int(m.group(1)), m.group(2)) if m else ''


groups = defaultdict(list)
for i, r in enumerate(rows[1:]):
    if not g(r, '日期') or not minute(r):
        continue
    groups[(g(r, '日期')[:10], minute(r), money(r))].append(i + 2)      # i+1 是 rows 下标, +1 是 XML 行号(表头=1)


def score(rn):
    r = rows[rn - 1]
    return (1 if g(r, '备注').strip() else 0) + (1 if g(r, '账户').strip() else 0)


plan = []
for key, rns in sorted(groups.items()):
    if len(rns) < 2:
        continue
    d, t, a = key
    rs = [rows[rn - 1] for rn in rns]
    ios = {g(r, '收支') for r in rs}
    accts = {g(r, '账户').strip() for r in rs}
    notes = {g(r, '备注').strip() for r in rs}
    keep = max(rns, key=lambda rn: (score(rn), -rn))
    if a <= 0:
        tier = 'review'                       # 0 元购多为同单多件, 不自动删
    elif len(ios) == 1 and len(accts) == 1 and (len(notes) == 1 or '' in notes):
        tier = 'safe'
    elif (len(rns) == 2 and len(ios) == 1 and '' in accts and '' in notes):
        tier = 'likely'
    else:
        tier = 'review'
    if tier in ('safe', 'likely') and '%s:%.2f' % (d, a) in EXCLUDE:
        tier = 'review'
    for rn in rns:
        r = rows[rn - 1]
        plan.append(dict(tier=tier, 行号=rn, 删除='是' if (tier in TIERS and rn != keep) else '否',
                         日期=d, 时间=t, 金额='%.2f' % a, 收支=g(r, '收支'), 账户=g(r, '账户'),
                         分类=g(r, '分类'), 子分类=g(r, '子分类'), 备注=g(r, '备注')[:40],
                         source_uid=g(r, 'source_uid'), 保留行号=keep))

cnt = defaultdict(int)
for p in plan:
    if p['删除'] == '是':
        cnt[p['tier']] += 1
print('重复组 %d / %d 行 | 计划删除 safe %d + likely %d, 保留 review %d' % (
    len({(p['日期'], p['时间'], p['金额']) for p in plan}), len(plan),
    cnt['safe'], cnt['likely'], sum(1 for p in plan if p['tier'] == 'review' and p['删除'] == '否')))
with open(PLAN, 'w', newline='', encoding='utf-8-sig') as f:
    w = csv.DictWriter(f, fieldnames=list(plan[0].keys()))
    w.writeheader()
    w.writerows(plan)
print('明细 ->', PLAN)

del_rns = {p['行号'] for p in plan if p['删除'] == '是'}
if not del_rns:
    print('没有要删的行。')
    sys.exit(0)
for p in plan:
    if p['删除'] == '是':
        print('  删 r%-5s %s %s %8s %s/%s %s' % (p['行号'], p['日期'], p['时间'], p['金额'],
                                                p['账户'] or '空', p['备注'] or '-', p['source_uid'][:18]))
if not APPLY:
    print('\n(未写账本; 确认无误后: set APPLY=1 && python apply_dedupe.py)')
    sys.exit(0)

# ---------------- 写账本 ----------------
t0 = time.perf_counter()
z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
root1 = etree.fromstring(z.read('xl/worksheets/sheet1.xml'))
z.close()
sd = root.find(U + 'sheetData')
removed = 0
for rowx in list(sd.findall(U + 'row')):
    if int(rowx.get('r')) in del_rns:
        sd.remove(rowx)
        removed += 1
assert removed == len(del_rns), '删除数量不一致: %d != %d' % (removed, len(del_rns))

# 行号重排(保持连续), 单元格 ref 同步
for i, rowx in enumerate(sd.findall(U + 'row'), start=1):
    rowx.set('r', str(i))
    for c in rowx.findall(U + 'c'):
        ref = c.get('r') or ''
        m = re.match(r'([A-Z]+)\d+$', ref)
        if m:
            c.set('r', '%s%d' % (m.group(1), i))
dim = root.find(U + 'dimension')
if dim is not None:
    dim.set('ref', 'A1:BA%d' % (len(sd.findall(U + 'row'))))

valid_before = sum(1 for r in rows[1:] if g(r, '日期'))
new_count = valid_before - len(del_rns)          # 与 verify_book 的「有效记录数」口径一致
for rowx in root1.find(U + 'sheetData').findall(U + 'row'):
    cells = rowx.findall(U + 'c')
    for j, c in enumerate(cells):
        tt = c.find(U + 'is/' + U + 't')
        vv = c.find(U + 'v')
        if ((tt.text if tt is not None else None) or (vv.text if vv is not None else None)) == 'records_count' and j + 1 < len(cells):
            nv = cells[j + 1].find(U + 'v')
            if nv is not None:
                nv.text = str(new_count)

if BOOK == REAL:
    bak = os.path.join(DATA, '账本.xlsx.bak_去重_%s' % time.strftime('%Y%m%d_%H%M%S'))
    shutil.copy2(BOOK, bak)
    print('备份 ->', bak)
fastbook.save_xlsx(BOOK, {
    'xl/worksheets/sheet1.xml': etree.tostring(root1, xml_declaration=True, encoding='UTF-8', standalone=True),
    'xl/worksheets/sheet2.xml': etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True),
})
print('已删除 %d 行, 剩余 %d 条, 用时 %.2fs' % (removed, new_count, time.perf_counter() - t0))

# 写后校验
z = zipfile.ZipFile(BOOK)
print('zip 完整:', z.testzip() is None)
z.close()
after = fastbook.read_sheet(BOOK, 'Records', keep_names=['日期', '时间', '金额'], cache=False)
print('复读记录数:', len(after) - 1)
sys.exit(0)
