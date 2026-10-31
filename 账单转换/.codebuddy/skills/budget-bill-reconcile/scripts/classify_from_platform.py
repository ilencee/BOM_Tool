# -*- coding: utf-8 -*-
r"""以平台账单自带的交易分类为基准, 推导 App 分类（默认只算不写）。

为什么: 备注关键词规则是"猜", 平台回单里的「交易分类」是商户类型, 属于原始事实。
做法: 支付宝「交易分类」(26 类) → App 一级/二级 映射; 微信/抖音回单没有可用分类, 不参与。
     只在一级分类与映射结果不同时才提建议; 一级已一致则保留现有子分类(避免无谓抖动)。

用法:
    python classify_from_platform.py            # 只算, 产出 清单\分类_平台基准.csv
    set APPLY=1 && python classify_from_platform.py   # 真写(先备份, 只写 high)
    set TIER=all && ...                         # 连 review 一起写
"""
import os, sys, csv, shutil, time, zipfile
from collections import Counter, defaultdict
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
SRC = os.path.join(LIST, '联合核对_匹配明细.csv')
OUT = os.path.join(LIST, '分类_平台基准.csv')
LOG = os.path.join(LIST, '改动日志_平台分类.csv')
APPLY = os.environ.get('APPLY') == '1'
TIER = os.environ.get('TIER') or 'high'
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
U = '{%s}' % NS

# 支付宝交易分类 -> App 一级（订单/收支类不参与）
MAP = {
    '餐饮美食': '餐饮美食', '日用百货': '日常购物', '家居家装': '日常购物',
    '数码电器': '日常购物', '服饰装扮': '日常购物', '美容美发': '日常购物',
    '母婴亲子': '日常购物', '运动户外': '日常购物',
    # 文化休闲/酒店旅游/保险 不采信: 支付宝会把美团外卖标成"文化休闲"、
    # 把收钱码小吃摊标成"酒店旅游"、把 iCloud 标成"文化休闲", 照搬会误伤
    '交通出行': '出行交通', '爱车养车': '出行交通',
    '充值缴费': '固定支出',
    '医疗健康': '医疗教育', '教育培训': '医疗教育',
    '商业服务': '其他杂项', '生活服务': '其他杂项', '信用借还': '其他杂项',
    '转账红包': '人情往来',
}
# 平台交易分类 -> 对应子分类（比按一级取默认更准; 空=只定一级）
FILL_SUB = {
    '餐饮美食': '三餐', '日用百货': '居家日用', '家居家装': '居家日用',
    '数码电器': '电子数码', '服饰装扮': '服饰鞋包', '美容美发': '个人护理',
    '文化休闲': '休闲观影', '酒店旅游': '旅游度假',
    '交通出行': '公共交通', '爱车养车': '维修保养', '保险': '车检车险',
    '充值缴费': '话费', '医疗健康': '日常用药',
    '商业服务': '零星支出', '生活服务': '零星支出', '信用借还': '零星支出',
    '转账红包': '红包礼金',
}
# 平台分类内部差异大(书籍/电影/游戏混在一起), 不自动补子分类
AMBIG_FILL = {'文化休闲', '爱车养车', '母婴亲子', '运动户外'}
SUB = FILL_SUB   # 兼容旧引用
# 平台分类太粗 / 两边都合理的组合 → 判定「保持现状」, 不自动改（已核对样例）
DEBATABLE = {
    ('日用百货', '餐饮美食'),     # 超市/便利店买吃的, 账本记餐饮更准
    ('生活服务', '餐饮美食'),     # 无人售货机
    ('生活服务', '工作办公'),     # 丰巢/邮政寄件 → 工作办公/快递寄件
    ('商业服务', '餐饮美食'),     # 个人收钱码小吃摊
    ('美容美发', '固定支出'),     # 理发 → 固定支出/理发
}
SKIP_CAT = {'投资理财', '收入', '退款', '其他', '亲友代付', '信用借还'}

COLS = ['分类', '子分类', 'category_id', 'category_name', 'subcategory_id', 'subcategory_name']
LEDGER = COLS + ['日期', '金额', '备注', 'source_uid']
COLIDX = {'分类': 1, '子分类': 2, 'category_id': 17, 'category_name': 18,
          'subcategory_id': 19, 'subcategory_name': 20}


def colname(i):
    s, i = '', i + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


rows = fastbook.read_sheet(BOOK, 'Records', keep_names=LEDGER)
hdr = rows[0]
ix = {n: hdr.index(n) for n in LEDGER}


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
    uid_row[g(r, 'source_uid')] = i + 2

# 人工已定的 uid（决定_分类修正.csv）优先于平台基准, 不再被覆盖
MANUAL = set()
_m = os.path.join(LIST, '决定_分类修正.csv')
if os.path.exists(_m):
    with open(_m, encoding='utf-8-sig') as f:
        MANUAL = {(r.get('source_uid') or '').strip() for r in csv.DictReader(f)} - {''}

seen, plan, decisions = set(), [], []
for m in csv.DictReader(open(SRC, encoding='utf-8-sig')):
    if m['平台'] != '支付宝':
        continue
    cat = (m['平台分类'] or '').strip()
    if cat in SKIP_CAT or cat not in MAP:
        continue
    uid = (m['账本uid'] or '').strip()
    if not uid or uid in seen or uid not in uid_row:
        continue
    if uid in MANUAL:
        continue                     # 人工已定, 平台基准不覆盖
    seen.add(uid)
    new1 = MAP[cat]
    cur1 = (m['账本分类'] or '').strip()
    cur2 = (m['账本子分类'] or '').strip()
    note = (m['回单对方'] + ' ' + m['商品说明'])[:36]
    row = dict(日期=m['账本日期'], 金额=m['金额'], 备注=note, 现分类=cur1, 现子分类=cur2,
               平台分类=cat, 建议分类=cur1, 建议子分类=cur2, 置信度='', source_uid=uid,
               rn=uid_row[uid])

    if new1 == cur1:
        if not cur2 and cat not in AMBIG_FILL and SUB.get(cat) and (cur1, SUB[cat]) in tax:
            row.update(置信度='fill', 建议子分类=SUB[cat])
            plan.append(row)
            decisions.append(dict(row, 决定='补齐'))
        else:
            decisions.append(dict(row, 决定='一致'))
        continue
    if (cat, cur1) in DEBATABLE:
        # 平台分类太粗 → 判定保持现状, 只留痕不写入
        row.update(置信度='keep')
        plan.append(row)
        decisions.append(dict(row, 决定='保持'))
        continue
    new2 = SUB.get(cat, '')
    if (new1, new2) not in tax:
        # 组合在账本里没出现过 → 退化为只定一级(子分类留空)
        new2 = '' if (new1, '') in tax else new2
    if (new1, new2) not in tax:
        continue
    row.update(置信度='high', 建议分类=new1, 建议子分类=new2)
    plan.append(row)
    decisions.append(dict(row, 决定='改写'))

print('决策 %d 条 | 建议 %d 条 (改写 %d / 补子分类 %d / 保持 %d)' % (
    len(decisions), len(plan),
    sum(1 for p in plan if p['置信度'] == 'high'),
    sum(1 for p in plan if p['置信度'] == 'fill'),
    sum(1 for p in plan if p['置信度'] == 'keep')))
c = Counter((p['平台分类'], p['现分类'], p['置信度']) for p in plan)
for (cat, cur, tier), n in c.most_common(15):
    print('  %-8s %-6s → %-6s %4d  %s' % (cat, cur, MAP[cat], n,
                                          {'keep': '保持(平台分类太粗)',
                                           'fill': '补子分类'}.get(tier, '改写')))

with open(OUT, 'w', newline='', encoding='utf-8-sig') as f:
    w = csv.DictWriter(f, fieldnames=['日期', '金额', '备注', '现分类', '现子分类', '平台分类',
                                      '建议分类', '建议子分类', '置信度', 'source_uid'])
    w.writeheader()
    w.writerows([{k: v for k, v in p.items() if k != 'rn'} for p in plan])
print('明细 ->', OUT)

# 决策表: 所有被平台基准判过的 uid, 供 analyze_budget 复判时跳过(不再反复冒出来)
DECIDE = os.path.join(LIST, '已定_分类.csv')
with open(DECIDE, 'w', newline='', encoding='utf-8-sig') as f:
    w = csv.writer(f)
    w.writerow(['source_uid', '日期', '金额', '平台分类', '决定',
                '原分类', '原子分类', '定案分类', '定案子分类'])
    for d in decisions:
        w.writerow([d['source_uid'], d['日期'], d['金额'], d['平台分类'], d['决定'],
                    d['现分类'], d['现子分类'], d['建议分类'], d['建议子分类']])
print('决策表 ->', DECIDE, '(%d 条)' % len(decisions))

targets = [p for p in plan if p['置信度'] in ('high', 'fill')]
if not targets:
    sys.exit(0)
print('本次写入 %d 条 (%s)' % (len(targets), TIER))
if not APPLY:
    print('(预览; set APPLY=1 && python classify_from_platform.py)')
    sys.exit(0)

z = zipfile.ZipFile(BOOK)
root = etree.fromstring(z.read('xl/worksheets/sheet2.xml'))
z.close()
sd = root.find(U + 'sheetData')
rowsx = {int(x.get('r')): x for x in sd.findall(U + 'row')}

for p in targets:
    rowx = rowsx[p['rn']]
    vals = dict(zip(COLS, (p['建议分类'], p['建议子分类'], *tax[(p['建议分类'], p['建议子分类'])])))
    for key, val in vals.items():
        ref = '%s%d' % (colname(COLIDX[key]), p['rn'])
        c2 = rowx.find('%sc[@r="%s"]' % (U, ref))
        if c2 is None:
            c2 = etree.SubElement(rowx, U + 'c')
            c2.set('r', ref)
        for ch in list(c2):
            c2.remove(ch)
        if val:
            c2.set('t', 'inlineStr')
            isx = etree.SubElement(c2, U + 'is')
            etree.SubElement(isx, U + 't').text = val
        else:
            c2.attrib.pop('t', None)

if BOOK == REAL:
    bak = os.path.join(DATA, '账本.xlsx.bak_平台分类_%s' % time.strftime('%Y%m%d_%H%M%S'))
    shutil.copy2(BOOK, bak)
    print('备份 ->', bak)
fastbook.save_xlsx(BOOK, {'xl/worksheets/sheet2.xml': etree.tostring(
    root, xml_declaration=True, encoding='UTF-8', standalone=True)})
with open(LOG, 'a', newline='', encoding='utf-8-sig') as f:
    w = csv.writer(f)
    if f.tell() == 0:
        w.writerow(['日期', '金额', '平台分类', '旧分类', '旧子分类', '新分类', '新子分类', 'source_uid'])
    for p in targets:
        w.writerow([p['日期'], p['金额'], p['平台分类'], p['现分类'], p['现子分类'],
                    p['建议分类'], p['建议子分类'], p['source_uid']])
print('已写入 %d 条; 日志 -> %s' % (len(targets), LOG))
z = zipfile.ZipFile(BOOK)
print('zip 完整:', z.testzip() is None)
z.close()
