#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""导入结果核对：拿 App 导入后的导出文件，和期望账本逐条比 UID。

用法:
    python check_import_result.py <App导入后导出的xlsx> [期望账本.xlsx]

默认期望账本 = ..\\数据\\账本_导入版.xlsx
输出:
    1) 两边条数与金额合计
    2) 缺失 UID（期望有、App 没有）—— 就是被 App 判为"重复"而跳过的记录
    3) 多出 UID（App 有、期望没有）—— 说明 App 原本就有的记录
    4) 同 UID 但金额/日期/账户/分类/收支不一致
"""
import os
import sys
import collections

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import fastbook

KEEP = ['日期', '时间', '金额', '收支', '账户', '分类', '子分类', '备注', 'source_uid']
BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def load(path):
    rows = fastbook.read_sheet(path, 'Records', keep_names=KEEP)
    hdr = rows[0]
    ix = {n: hdr.index(n) for n in KEEP if n in hdr}
    out = {}
    for r in rows[1:]:
        def g(n):
            k = ix.get(n)
            if k is None or k >= len(r) or r[k] is None:
                return ''
            return str(r[k])
        uid = g('source_uid').strip()
        if not uid:
            continue
        out[uid] = {n: g(n) for n in KEEP}
        try:
            out[uid]['_amt'] = float(g('金额') or 0)
        except ValueError:
            out[uid]['_amt'] = 0.0
    return out


def total(recs):
    d = collections.defaultdict(float)
    for x in recs.values():
        d[x['收支']] += x['_amt']
    return d


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 2
    act_p = sys.argv[1]
    exp_p = sys.argv[2] if len(sys.argv) > 2 else os.path.join(BASE, '数据', '账本_导入版.xlsx')
    if not os.path.exists(act_p):
        print('文件不存在:', act_p)
        return 2

    act = load(act_p)
    exp = load(exp_p)
    print('App 导出 : %s  %d 条' % (os.path.basename(act_p), len(act)))
    print('期望账本 : %s  %d 条' % (os.path.basename(exp_p), len(exp)))

    ta, te = total(act), total(exp)
    keys = sorted(set(ta) | set(te))
    print('\n-- 金额合计 --')
    for k in keys:
        flag = '' if abs(ta[k] - te[k]) < 0.005 else '  <<< 差 %+.2f' % (ta[k] - te[k])
        print('  %-4s 期望 %12.2f  实际 %12.2f%s' % (k, te[k], ta[k], flag))

    miss = [u for u in exp if u not in act]
    extra = [u for u in act if u not in exp]
    print('\n-- 条数 --')
    print('  缺失（期望有、App 没有）: %d 条' % len(miss))
    print('  多出（App 有、期望没有）: %d 条' % len(extra))

    if miss:
        ms = sum(exp[u]['_amt'] for u in miss if exp[u]['收支'] == '支出')
        print('\n-- 缺失明细（按日期） --')
        for u in sorted(miss, key=lambda x: (exp[x]['日期'], exp[x]['时间'])):
            x = exp[u]
            print('  %s %s %9.2f %-4s %-8s %-10s %s' % (
                x['日期'], x['时间'][:8], x['_amt'], x['收支'], x['账户'][:8],
                x['分类'][:10], x['备注'][:24]))
            print('        uid=%s' % u)
        print('  缺失中支出合计: %.2f' % ms)

    if extra:
        print('\n-- 多出明细 --')
        for u in sorted(extra, key=lambda x: (act[x]['日期'], act[x]['时间'])):
            x = act[u]
            print('  %s %s %9.2f %-4s %-8s %-10s %s' % (
                x['日期'], x['时间'][:8], x['_amt'], x['收支'], x['账户'][:8],
                x['分类'][:10], x['备注'][:24]))
            print('        uid=%s' % u)

    chg = []
    for u in exp:
        if u not in act:
            continue
        d = [f for f in ('日期', '金额', '收支', '账户', '分类', '子分类', '备注')
             if exp[u][f] != act[u][f]]
        # 时间只比到分钟: App 导出会截掉秒
        if exp[u]['时间'][:5] != act[u]['时间'][:5]:
            d.append('时间')
        if d:
            chg.append((u, d))
    print('\n-- 同 UID 内容不一致: %d 条 --' % len(chg))
    for u, d in chg[:30]:
        print('  %s %s %s' % (exp[u]['日期'], u, ','.join(d)))
        for f in d:
            print('        %-6s %r → %r' % (f, exp[u][f], act[u][f]))

    print('\n-- 结论 --')
    if not miss and not extra and not chg:
        print('  完全一致，导入无丢失。')
    elif miss:
        print('  App 少 %d 条（合计支出 %.2f 元），多半就是它判为"重复"跳过的那些。' % (
            len(miss), sum(exp[u]['_amt'] for u in miss if exp[u]['收支'] == '支出')))
        print('  如果这些记录 App 里确实已有（日期金额都对得上），跳过是正确的；')
        print('  若确认 App 里没有，需要把这 %d 条单独导出成一个小包再导一次。' % len(miss))
    return 0


if __name__ == '__main__':
    sys.exit(main())
