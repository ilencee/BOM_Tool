# -*- coding: utf-8 -*-
r"""以「使用过的分类」为准，合并「从未使用」的一级分类（不修改源文件）。

规则（2026-10-18 确认）:
  支出:
    交通出行 -> 出行交通        汽车 -> 出行交通
    日用品   -> 日常购物        家电 -> 日常购物
    美容     -> 日常购物        商户消费 -> 日常购物
    生活服务 -> 日常购物
    文化休闲 -> 娱乐休闲        充值缴费 -> 固定支出
    微信红包（单发） -> 人情往来  转账红包 -> 人情往来
    居家     -> 住房物业
  收入:
    微信红包 -> 红包            奖金/兼职/外快/报销 -> 工资
    红包（重复的空定义，id 728349998625849344） -> 删除
  保留: 住房物业 / 信用借还 / 投资理财 / 投资 / 二维码收款 / 未分类

安全约束:
  - 只删一级分类定义与其名下子分类，不动 Records 任何一行
  - 删除前断言：待删 id 不被任何记录引用（否则中止）
  - 重排行号、修 dimension、同步 manifest 计数

用法:
  python merge_unused_categories.py                  # 账本.xlsx -> 账本_分类合并.xlsx
  python merge_unused_categories.py 源.xlsx 目标.xlsx
"""
import os, sys, csv, zipfile, datetime
from lxml import etree

NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
RID = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'


def base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d


BASE = os.environ.get('BUDGET_BASE') or base_dir()
SRC = sys.argv[1] if len(sys.argv) > 1 else os.path.join(BASE, '数据', '账本.xlsx')
DST = sys.argv[2] if len(sys.argv) > 2 else os.path.join(BASE, '数据', '账本_分类合并.xlsx')
MAP_CSV = os.path.join(BASE, '清单', '分类合并映射.csv')

# 未使用一级分类 -> 接收方（按名称精确匹配）
MERGE = {
    ('交通出行', 'False'): ('出行交通', '同义换序'),
    ('汽车', 'False'): ('出行交通', '油费/车险/维修已在子分类'),
    ('日用品', 'False'): ('日常购物', '已有「居家日用」子分类'),
    ('家电', 'False'): ('日常购物', '已有「电子数码」子分类'),
    ('美容', 'False'): ('日常购物', '已有「个人护理」子分类'),
    ('商户消费', 'False'): ('日常购物', '渠道词，非支出用途'),
    ('生活服务', 'False'): ('日常购物', '家政/维修/快递偏日常'),
    ('文化休闲', 'False'): ('娱乐休闲', '同义换序'),
    ('充值缴费', 'False'): ('固定支出', '话费/宽带已在固定支出'),
    ('微信红包（单发）', 'False'): ('人情往来', '红包属人情往来'),
    ('转账红包', 'False'): ('人情往来', '现有家人转账即记在此'),
    ('居家', 'False'): ('住房物业', '房租/物业/水电同一场景'),
    ('微信红包', 'True'): ('红包', '同义'),
    ('奖金', 'True'): ('工资', '工资子分类已含奖金'),
    ('兼职', 'True'): ('工资', '工资子分类已含兼职'),
    ('外快', 'True'): ('工资', '工资子分类已含提成/补贴'),
    ('报销', 'True'): ('工资', '工资子分类已含报销'),
}
# 同名重复的空定义：只删这一条（在用那条 id 为 634178915421650944）
DROP_DUP_IDS = {'728349998625849344___defaultOwner__'}


def sheet_paths(z):
    wb = etree.fromstring(z.read('xl/workbook.xml'))
    rels = etree.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    m = {r.get('Id'): r.get('Target') for r in rels}
    out = {}
    for s in wb.iter(NS + 'sheet'):
        t = m[s.get(RID + 'id')].lstrip('/')
        out[s.get('name')] = t if t.startswith('xl/') else 'xl/' + t
    return out


def cv(c):
    if c is None:
        return ''
    isn = c.find(NS + 'is')
    if isn is not None:
        return ''.join(isn.itertext())
    v = c.find(NS + 'v')
    return (v.text or '') if v is not None else ''


def col_of(ref):
    return ''.join(ch for ch in ref if ch.isalpha())


def rows_of(root):
    return root.find(NS + 'sheetData').findall(NS + 'row')


def cells_map(row):
    return {col_of(c.get('r')): (c, cv(c)) for c in row.findall(NS + 'c')}


def renumber(root):
    n = 0
    for r in rows_of(root):
        n += 1
        r.set('r', str(n))
        for c in r.findall(NS + 'c'):
            c.set('r', col_of(c.get('r')) + str(n))
    return n


def set_dim(root, last_col, last_row):
    dim = root.find(NS + 'dimension')
    if dim is not None:
        dim.set('ref', 'A1:%s%d' % (last_col, last_row))


def norm_inc(v):
    return 'True' if str(v).strip().lower() in ('true', '1') else 'False'


def main():
    if not os.path.exists(SRC):
        sys.exit('源文件不存在: %s' % SRC)
    zin = zipfile.ZipFile(SRC)
    S = sheet_paths(zin)
    cat_root = etree.fromstring(zin.read(S['Categories']))
    sub_root = etree.fromstring(zin.read(S['Subcategories']))
    rec_root = etree.fromstring(zin.read(S['Records']))
    man_root = etree.fromstring(zin.read(S['_Manifest']))

    # ---------- 读现有分类 ----------
    cat_rows = rows_of(cat_root)
    hdr = cells_map(cat_rows[0])
    idx = {v: k for k, (c, v) in hdr.items()}  # 列名 -> 列字母

    def cget(row, field):
        return cells_map(row).get(idx[field], (None, ''))[1]

    cats = []
    for r in cat_rows[1:]:
        nm = cget(r, 'name')
        if not nm:
            continue
        cats.append(dict(row=r, id=cget(r, 'source_uid'), name=nm,
                         inc=norm_inc(cget(r, 'is_income'))))

    # ---------- 记录引用集合（安全断言用） ----------
    rec_cids, rec_sids = set(), set()
    rh = cells_map(rows_of(rec_root)[0])
    ridx = {v: k for k, (c, v) in rh.items()}
    for r in rows_of(rec_root)[1:]:
        m = cells_map(r)
        if not m.get(ridx['source_uid'], (None, ''))[1].strip():
            continue
        rec_cids.add(m.get(ridx['category_id'], (None, ''))[1])
        rec_sids.add(m.get(ridx['subcategory_id'], (None, ''))[1])
    rec_sids.discard('')

    # ---------- 决定删除哪些一级分类 ----------
    drop_ids, mapping_rows = set(), []
    for c in cats:
        key = (c['name'], c['inc'])
        if key in MERGE and c['id'] not in rec_cids:
            drop_ids.add(c['id'])
            mapping_rows.append([c['name'], '支出' if c['inc'] == 'False' else '收入',
                                 MERGE[key][0], MERGE[key][1], c['id'], 0])
        elif c['id'] in DROP_DUP_IDS:
            drop_ids.add(c['id'])
            mapping_rows.append([c['name'], '支出' if c['inc'] == 'False' else '收入',
                                 '红包（保留在用那条）', '同名重复定义，且未被引用', c['id'], 0])

    # 安全断言：待删分类不得被任何记录引用
    bad = drop_ids & rec_cids
    if bad:
        sys.exit('中止：以下待删分类仍被记录引用 -> %s' % sorted(bad))
    print('待删一级分类 %d 个，均未被记录引用' % len(drop_ids))

    # ---------- 删分类行 ----------
    n_cat_before = len(cats)
    sd = cat_root.find(NS + 'sheetData')
    for r in list(sd.findall(NS + 'row'))[1:]:
        if cget(r, 'source_uid') in drop_ids:
            sd.remove(r)

    # ---------- 删其名下子分类 ----------
    sub_rows = rows_of(sub_root)
    sh = cells_map(sub_rows[0])
    sidx = {v: k for k, (c, v) in sh.items()}
    sd_sub = sub_root.find(NS + 'sheetData')
    n_sub_del = {}
    for r in list(sd_sub.findall(NS + 'row'))[1:]:
        m = cells_map(r)
        cid = m.get(sidx['category_id'], (None, ''))[1]
        if cid in drop_ids:
            sname = m.get(sidx['name'], (None, ''))[1]
            if m.get(sidx['source_uid'], (None, ''))[1] in rec_sids:
                sys.exit('中止：子分类 %s 仍被记录引用' % sname)
            n_sub_del[cid] = n_sub_del.get(cid, 0) + 1
            sd_sub.remove(r)

    # 把子分类删除数回填映射表
    for row in mapping_rows:
        row[5] = n_sub_del.get(row[4], 0)

    # ---------- 重排 + dimension ----------
    n_cat = renumber(cat_root)
    n_sub = renumber(sub_root)
    set_dim(cat_root, 'H', n_cat)
    set_dim(sub_root, 'H', n_sub)
    print('Categories: %d -> %d 行（数据 %d）' % (n_cat_before, n_cat, n_cat - 1))
    print('Subcategories: %d -> %d 行（数据 %d）；删除子分类 %d 个'
          % (len(sub_rows), n_sub, n_sub - 1, sum(n_sub_del.values())))

    # ---------- manifest 计数 ----------
    man = {}
    for r in rows_of(man_root)[1:]:
        cells = r.findall(NS + 'c')
        if len(cells) < 2:
            continue
        man[cv(cells[0])] = cells[1]
    for k, v in (('categories_count', n_cat - 1), ('subcategories_count', n_sub - 1)):
        cell = man.get(k)
        if cell is None:
            print('  [警告] manifest 缺 %s' % k)
            continue
        isn = cell.find(NS + 'is')
        if isn is not None:
            for t in isn.iter(NS + 't'):
                t.text = str(v)
        else:
            vn = cell.find(NS + 'v')
            if vn is not None:
                vn.text = str(v)
    # 标记修改时间（不动 export_id，避免影响 App 判重语义）
    cell = man.get('exported_at_utc')
    if cell is not None:
        ts = datetime.datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.') + '%03dZ' % (datetime.datetime.utcnow().microsecond // 1000)
        isn = cell.find(NS + 'is')
        if isn is not None:
            for t in isn.iter(NS + 't'):
                t.text = ts
        else:
            vn = cell.find(NS + 'v')
            if vn is not None:
                vn.text = ts
    print('Manifest: categories_count=%d subcategories_count=%d' % (n_cat - 1, n_sub - 1))

    # ---------- 写回 ----------
    changed = {
        S['Categories']: etree.tostring(cat_root, xml_declaration=True, encoding='UTF-8', standalone=True),
        S['Subcategories']: etree.tostring(sub_root, xml_declaration=True, encoding='UTF-8', standalone=True),
        S['_Manifest']: etree.tostring(man_root, xml_declaration=True, encoding='UTF-8', standalone=True),
    }
    os.makedirs(os.path.dirname(DST), exist_ok=True)
    tmp = DST + '.tmp'
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for it in zin.infolist():
            data = changed.get(it.filename)
            if data is None:
                data = zin.read(it.filename)
            zi = zipfile.ZipInfo(it.filename, date_time=it.date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED if it.filename.endswith(('.xml', '.rels')) else it.compress_type
            zi.external_attr = it.external_attr
            zout.writestr(zi, data)
    zin.close()
    if os.path.exists(DST):
        os.remove(DST)
    os.replace(tmp, DST)
    print('已写出 %s（%.1f KB）' % (DST, os.path.getsize(DST) / 1024))

    # ---------- 映射表 ----------
    os.makedirs(os.path.dirname(MAP_CSV), exist_ok=True)
    with open(MAP_CSV, 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.writer(f)
        w.writerow(['未使用一级分类', '类型', '合并到', '依据', '被删分类ID', '连带删除子分类数'])
        w.writerows(sorted(mapping_rows, key=lambda x: (x[1], x[2])))
    print('映射表 -> %s（%d 条）' % (MAP_CSV, len(mapping_rows)))


if __name__ == '__main__':
    main()
