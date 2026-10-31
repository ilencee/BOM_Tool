# -*- coding: utf-8 -*-
r"""把修正账本修成 App 可导入的干净副本（不修改源文件）。

修复项（针对 2026-10-18 实测缺陷）:
  1. Records 里的空行 <row r="2090"/> —— 导致表内 2548 行 vs manifest 2547 不一致
  2. Accounts 重复行号 r="7"（支付宝 / 抖音月付 撞号）—— 严格解析器会吞掉一行
  3. Attachments 仍保留 168 行，但图片已剥离、BA 列全空、media 为 0 —— 死引用
     → 清空附件表、manifest 改 attachments_count=0 / images_embedded=0、source_has_image 归 0
  4. 同步 records_count、dimension、exported_at_utc

用法:
  python fix_import_book.py                 # 默认 数据\账本.xlsx -> 数据\账本_导入版.xlsx
  python fix_import_book.py 源.xlsx 目标.xlsx
"""
import os, re, sys, zipfile, shutil, datetime, uuid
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
DST = sys.argv[2] if len(sys.argv) > 2 else os.path.join(BASE, '数据', '账本_导入版.xlsx')


def col_of(ref):
    return ''.join(ch for ch in ref if ch.isalpha())


def sheet_paths(z):
    wb = etree.fromstring(z.read('xl/workbook.xml'))
    rels = etree.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    m = {r.get('Id'): r.get('Target') for r in rels}
    out = {}
    for s in wb.iter(NS + 'sheet'):
        t = m[s.get(RID + 'id')].lstrip('/')
        out[s.get('name')] = t if t.startswith('xl/') else 'xl/' + t
    return out


def renumber(root):
    """按物理顺序重排行号：表头恒为 1，数据从 2 连续。单元格引用同步改写。"""
    rows = root.find(NS + 'sheetData').findall(NS + 'row')
    n = 0
    for r in rows:
        n += 1
        r.set('r', str(n))
        for c in r.findall(NS + 'c'):
            col = col_of(c.get('r'))
            c.set('r', col + str(n))
    return n


def set_dim(root, last_col, last_row):
    dim = root.find(NS + 'dimension')
    if dim is not None:
        dim.set('ref', 'A1:%s%d' % (last_col, last_row))


def main():
    if not os.path.exists(SRC):
        sys.exit('源文件不存在: %s' % SRC)
    zin = zipfile.ZipFile(SRC)
    S = sheet_paths(zin)

    rec_root = etree.fromstring(zin.read(S['Records']))
    acc_root = etree.fromstring(zin.read(S['Accounts']))
    att_root = etree.fromstring(zin.read(S['Attachments']))
    man_root = etree.fromstring(zin.read(S['_Manifest']))

    # ---- 1. Records 去掉空行 ----
    sd = rec_root.find(NS + 'sheetData')
    empty = [r for r in sd.findall(NS + 'row') if len(r.findall(NS + 'c')) == 0]
    for r in empty:
        sd.remove(r)
    print('删除空行 %d 个: %s' % (len(empty), [r.get('r') for r in empty]))

    # ---- 2. Accounts 重排行号（修 r=7 撞号） ----
    n_acc = renumber(acc_root)
    set_dim(acc_root, 'H', n_acc)
    print('Accounts 行号重排 -> 共 %d 行' % n_acc)

    # ---- 3. Records 重排行号 + source_has_image 归 0 ----
    n_rec = renumber(rec_root)
    set_dim(rec_root, 'BA', n_rec)
    hdr = {}
    for c in sd.find(NS + 'row').findall(NS + 'c'):
        hdr[col_of(c.get('r'))] = (c.find(NS + 'is').itertext() if c.find(NS + 'is') is not None else [''])
    seq = [''.join(c.find(NS + 'is').itertext()) if c.find(NS + 'is') is not None else '' for c in sd.find(NS + 'row').findall(NS + 'c')]
    idx = {name: i for i, name in enumerate(seq)}
    col_shi = None
    # 找到 source_has_image 所在列字母
    for i, name in enumerate(seq):
        if name == 'source_has_image':
            col_shi = col_letter(i + 1)
    n_img_fix = 0
    if col_shi:
        for r in sd.findall(NS + 'row')[1:]:
            for c in r.findall(NS + 'c'):
                if col_of(c.get('r')) != col_shi:
                    continue
                isn = c.find(NS + 'is')
                vn = c.find(NS + 'v')
                cur = ''.join(isn.itertext()).strip() if isn is not None else (vn.text or '').strip() if vn is not None else ''
                if cur == '1':
                    if isn is not None:
                        for t in isn.iter(NS + 't'):
                            t.text = '0'
                    elif vn is not None:
                        vn.text = '0'
                    n_img_fix += 1
    print('Records 行号重排 -> 共 %d 行（数据 %d）；source_has_image 1→0 %d 条' % (n_rec, n_rec - 1, n_img_fix))

    # ---- 4. Attachments 只留表头 ----
    sd_att = att_root.find(NS + 'sheetData')
    att_rows = sd_att.findall(NS + 'row')
    for r in att_rows[1:]:
        sd_att.remove(r)
    set_dim(att_root, 'J', 1)
    print('Attachments 清空：%d 行 -> 仅表头' % (len(att_rows) - 1))

    # ---- 5. Manifest 同步 ----
    man = {}
    for r in man_root.find(NS + 'sheetData').findall(NS + 'row')[1:]:
        cells = r.findall(NS + 'c')
        if len(cells) < 2:
            continue
        k = ''.join(cells[0].itertext())
        man[k] = cells[1]
    upd = {
        'records_count': str(n_rec - 1),
        'attachments_count': '0',
        'images_embedded': '0',
        'export_id': str(uuid.uuid4()),
        'exported_at_utc': datetime.datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.') + '%03dZ' % (datetime.datetime.utcnow().microsecond // 1000),
    }
    for k, v in upd.items():
        cell = man.get(k)
        if cell is None:
            print('  [警告] manifest 缺字段 %s' % k)
            continue
        isn = cell.find(NS + 'is')
        if isn is not None:
            for t in isn.iter(NS + 't'):
                t.text = v
        else:
            vn = cell.find(NS + 'v')
            if vn is not None:
                vn.text = v
    print('Manifest 更新: %s' % upd)

    # ---- 写回 ----
    changed = {
        S['Records']: etree.tostring(rec_root, xml_declaration=True, encoding='UTF-8', standalone=True),
        S['Accounts']: etree.tostring(acc_root, xml_declaration=True, encoding='UTF-8', standalone=True),
        S['Attachments']: etree.tostring(att_root, xml_declaration=True, encoding='UTF-8', standalone=True),
        S['_Manifest']: etree.tostring(man_root, xml_declaration=True, encoding='UTF-8', standalone=True),
    }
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


def col_letter(n):
    s = ''
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


if __name__ == '__main__':
    main()
