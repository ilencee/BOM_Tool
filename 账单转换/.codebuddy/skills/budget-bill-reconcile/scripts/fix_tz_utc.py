# -*- coding: utf-8 -*-
r"""修正 occurred_at_utc 写成本地时间的记录（少减 8 小时）。

背景:
    App 导出里 `日期/时间` = 本地时间(UTC+8), `occurred_at_utc` = 真 UTC。
    正常记录满足 时间 = utc + 8h。账本里有少量记录(秒级补录时)把本地时间
    直接写进了 utc(offset=0)，App 导入后会显示成 +8h、甚至跨到第二天。

做法:
    找出 offset == 0 的记录，把 occurred_at_utc 改为 (日期+时间) - 8h，
    只改 AC 列(inlineStr)，其余字节不动；源文件先备份。

用法:
    python fix_tz_utc.py                 # 预览，不写
    set APPLY=1 && python fix_tz_utc.py  # 备份并写入 数据\账本.xlsx
    set BOOK=xxx.xlsx && python fix_tz_utc.py
"""
import os
import re
import sys
import shutil
import zipfile
import datetime

from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
import fastbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(BASE, '数据')
BOOK = os.environ.get('BOOK') or os.path.join(DATA, '账本.xlsx')
APPLY = os.environ.get('APPLY') == '1'
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
U = '{%s}' % NS
RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'


def sheet_path(z, name):
    wb = etree.fromstring(z.read('xl/workbook.xml'))
    rels = etree.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    rid = {r.get('Id'): r.get('Target') for r in rels}
    for s in wb.iter(U + 'sheet'):
        if s.get('name') == name:
            t = rid[s.get('{%s}id' % RNS)].lstrip('/')
            return t if t.startswith('xl/') else 'xl/' + t
    raise KeyError(name)


def col_letters(ref):
    return ''.join(ch for ch in ref if ch.isalpha())


def main():
    z = zipfile.ZipFile(BOOK)
    sp = sheet_path(z, 'Records')
    root = etree.fromstring(z.read(sp))
    rows = list(root.iter(U + 'row'))
    hdr = {col_letters(c.get('r')): ''.join(c.itertext()) for c in rows[0].findall(U + 'c')}
    inv = {v: k for k, v in hdr.items()}
    c_date, c_time = inv['日期'], inv['时间']
    c_uid, c_utc = inv['source_uid'], inv['occurred_at_utc']

    def get(row, col):
        for c in row.findall(U + 'c'):
            if col_letters(c.get('r')) == col:
                return ''.join(c.itertext())
        return ''

    fixes = []
    for row in rows[1:]:
        if not row.findall(U + 'c'):
            continue
        d, t = get(row, c_date), get(row, c_time)
        raw_utc = get(row, c_utc)
        if not (d and t and raw_utc):
            continue
        m = re.match(r'(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})', raw_utc)
        if not m:
            continue
        y, mo, dd, hh, mi, ss = (int(x) for x in m.groups())
        utc = datetime.datetime(y, mo, dd, hh, mi, ss)
        try:
            loc = datetime.datetime.strptime(
                '%s %s' % (d, t if t.count(':') == 2 else t + ':00'), '%Y-%m-%d %H:%M:%S')
        except ValueError:
            continue
        if abs((loc - utc).total_seconds()) < 60:
            new_utc = loc - datetime.timedelta(hours=8)
            fixes.append((row.get('r'), get(row, c_uid), d, t, raw_utc,
                          new_utc.strftime('%Y-%m-%dT%H:%M:%S.000Z')))

    print('文件:', BOOK)
    print('需修正(本地时间写进了 utc 列): %d 条' % len(fixes))
    for f in fixes[:8]:
        print('  r%-5s %s %s %s  %s → %s' % (f[0], f[2], f[3], f[1][:16], f[4], f[5]))
    if len(fixes) > 8:
        print('  ... 共 %d 条' % len(fixes))
    if not fixes:
        print('无需修正。')
        return 0
    if not APPLY:
        print('\n预览模式，未写入。加 APPLY=1 执行。')
        return 0

    ts = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
    bak = BOOK + '.bak_tz_' + ts
    shutil.copy2(BOOK, bak)
    print('\n备份 ->', os.path.basename(bak))

    raw = z.read(sp).decode('utf-8')
    z.close()
    n = 0
    for rn, uid, d, t, old, new in fixes:
        pat = re.compile(r'(<c r="%s%s"[^>]*>)(.*?)(</c>)' % (c_utc, rn), re.S)
        m = pat.search(raw)
        if not m:
            print('  跳过(未找到单元格): r%s' % rn)
            continue
        inner = m.group(2)
        if old not in inner:
            print('  跳过(内容不符): r%s' % rn)
            continue
        raw = raw[:m.start()] + m.group(1) + inner.replace(old, new) + m.group(3) + raw[m.end():]
        n += 1
    print('已改写单元格:', n)
    fastbook.save_xlsx(BOOK, {sp: raw.encode('utf-8')}, out_path=BOOK)
    print('写回完成')
    return 0


if __name__ == '__main__':
    sys.exit(main())
