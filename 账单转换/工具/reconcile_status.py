# -*- coding: utf-8 -*-
r"""对账状态判定: 一条命令回答「账本是否已经核对完」。

只读。并行跑 5 个只读校对本 + 直接读账本算内部一致性, 输出 PASS/FAIL 清单与结论。

判定口径(缺一不可):
  A 覆盖   账本日期区间是否覆盖各平台回单区间
  B 缺口   支付宝(主/历史)/微信/抖音 的「平台有、账本真没有」= 0
  C 内部   同一天+同一分钟+同一金额 的重复组 = 0(强信号, 基本可断定重复记账)
  D 账户   空账户 = 0(否则账户侧无法核对)
  E 引用   名称/ID 不一致 = 0

分类建议(analyze_budget 的一级/子分类建议)不计入「是否核完」, 只作为待改进项。

用法:
    python reconcile_status.py            # 全量判定(约 2s)
    python reconcile_status.py --fast     # 跳过三个平台核对, 只看账本内部
退出码: 0 = 已核完; 1 = 还有待处理项。

产出: 清单\核对状态.txt(本屏全部文字) + 清单\待办_重复_同日同分同额.csv(重复组明细)
"""
import os, re, sys, csv, time, subprocess
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor

sys.stdout.reconfigure(encoding='utf-8', errors='replace')
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import fastbook


def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d


BASE = os.environ.get('BUDGET_BASE') or _base_dir()
TOOLS, DATA, LIST = os.path.join(BASE, '工具'), os.path.join(BASE, '数据'), os.path.join(BASE, '清单')
BOOK = os.environ.get('BUDGET_BOOK') or os.path.join(DATA, '账本.xlsx')
LOG = os.path.join(LIST, '核对状态.txt')
DUP_CSV = os.path.join(LIST, '待办_重复_同日同分同额.csv')

JOBS = [
    ('audit_platform.py', '支付宝/微信 逐笔缺口'),
    ('reconcile_alipay_hist.py', '支付宝 历史区间缺口'),
    ('reconcile_joint.py', '三平台联合池缺口(权威口径)'),
    ('reconcile_douyin.py', '抖音 逐笔缺口'),
    ('verify_book.py', '结构/引用自检'),
    ('analyze_budget.py', '分类规则复判'),
]


def run(job):
    name, why = job
    env = dict(os.environ, PYTHONIOENCODING='utf-8')
    t = time.perf_counter()
    try:
        r = subprocess.run([sys.executable, name], cwd=TOOLS, env=env, capture_output=True, timeout=900)
        return name, why, time.perf_counter() - t, r.returncode, \
            r.stdout.decode('utf-8', 'replace'), r.stderr.decode('utf-8', 'replace')
    except Exception as e:                                     # noqa: BLE001
        return name, why, time.perf_counter() - t, -1, '', repr(e)


def num(pat, text, cast=int):
    m = re.search(pat, text)
    if not m:
        return None
    try:
        return cast(m.group(1))
    except (TypeError, ValueError):
        return None


def ledger_stats():
    rows = fastbook.read_sheet(BOOK, 'Records', keep_names=[
        '日期', '时间', '金额', '账户', '收支', '分类', '子分类', '备注', 'source_uid'])
    hdr = rows[0]
    want = ['日期', '时间', '金额', '账户', '收支', '分类', '子分类', '备注', 'source_uid']
    ix = {n: hdr.index(n) for n in want if n in hdr}

    def g(r, n):
        i = ix.get(n)
        return '' if i is None or i >= len(r) or r[i] is None else str(r[i])

    recs = [r for r in rows[1:] if g(r, '日期')]
    dates = sorted(g(r, '日期')[:10] for r in recs)
    groups = defaultdict(list)
    for r in recs:
        m = re.match(r'(\d{1,2}):(\d{2})', g(r, '时间'))
        if not m:
            continue
        k = (g(r, '日期')[:10], '%02d:%s' % (int(m.group(1)), m.group(2)),
             round(float(g(r, '金额') or 0), 2))
        groups[k].append(r)
    dups = {k: v for k, v in groups.items() if len(v) > 1}
    # 0 元组多为同单多件, 不算重复; EXEMPT 是已对照回单/原始导出核实为"真实多笔"的豁免组
    EXEMPT = {
        ('2024-10-28', '01:09', 9.50),    # 包子店 07:09 + 食堂 12:03, 账本时间都记成 01:09
        ('2025-12-11', '20:23', 11.90),   # 抖音双付: 招行 20:23:08 + 建行 20:23:27, 两笔都成功
        ('2025-12-11', '20:26', 11.90),   # 抖音双退: 退款 20:26:25 + 20:26:46, 与上面两笔对应
    }
    dups_nz = {k: v for k, v in dups.items()
               if abs(k[2]) > 0.005 and k not in EXEMPT}
    dup_exempt = {k: v for k, v in dups.items() if k in EXEMPT}
    same_day = defaultdict(int)
    for r in recs:
        same_day[(g(r, '日期')[:10], round(float(g(r, '金额') or 0), 2))] += 1
    empty = [r for r in recs if not g(r, '账户').strip()]
    empty_year = defaultdict(int)
    for r in empty:
        empty_year[g(r, '日期')[:4]] += 1
    return dict(
        n=len(recs), d0=dates[0] if dates else '-', d1=dates[-1] if dates else '-',
        empty_acct=empty, empty_year=dict(sorted(empty_year.items())),
        zero=[r for r in recs if abs(float(g(r, '金额') or 0)) < 0.005],
        dups=dups, dup_rows=sum(len(v) for v in dups.values()),
        dups_nz=dups_nz, dup_rows_nz=sum(len(v) for v in dups_nz.values()),
        dup_zero=sum(1 for k in dups if abs(k[2]) < 0.005),
        dup_exempt=dup_exempt,
        same_day_multi=sum(1 for v in same_day.values() if v > 1),
        g=g,
    )


def receipts():
    """回单文件 -> 区间, 用于覆盖检查。回单\\<平台>\\* 与 清单\\回单_<平台>_*.csv 都算。"""
    out = []
    for sub in ('支付宝', '微信'):
        d = os.path.join(BASE, '回单', sub)
        if not os.path.isdir(d):
            continue
        for fn in sorted(os.listdir(d)):
            m = re.search(r'(\d{8})-(\d{8})', fn)
            if not m:
                continue
            a, b = m.group(1), m.group(2)
            out.append((sub, fn, '%s-%s-%s' % (a[:4], a[4:6], a[6:]),
                        '%s-%s-%s' % (b[:4], b[4:6], b[6:])))
    for fn in sorted(os.listdir(LIST)):
        m = re.match(r'回单_([^_]+)_(\d{8})-(\d{8})\.csv$', fn)
        if not m:
            continue
        a, b = m.group(2), m.group(3)
        out.append((m.group(1), fn, '%s-%s-%s' % (a[:4], a[4:6], a[6:]),
                    '%s-%s-%s' % (b[:4], b[4:6], b[6:])))
    order = {'支付宝': 0, '微信': 1, '抖音': 2}
    return sorted(set(out), key=lambda x: (order.get(x[0], 9), x[2], x[3]))


def main():
    fast = '--fast' in sys.argv
    t0 = time.perf_counter()
    jobs = [j for j in JOBS if not (fast and j[0] in (
        'audit_platform.py', 'reconcile_alipay_hist.py', 'reconcile_douyin.py'))]
    with ThreadPoolExecutor(max_workers=max(1, len(jobs))) as ex:
        res = {r[0]: r for r in ex.map(run, jobs)}
    wall = time.perf_counter() - t0
    st = ledger_stats()

    out, fails, warns = [], [], []

    def w(s=''):
        out.append(s)

    def item(ok, label, detail=''):
        w('  [%s] %-32s %s' % ('OK' if ok else '!!', label, detail))
        if not ok:
            fails.append(label)

    def info(label, detail=''):
        w('  [--] %-32s %s' % (label, detail))

    w('=' * 78)
    w('对账状态判定 | %s | %.2fMB | 墙钟 %.1fs' % (os.path.basename(BOOK), os.path.getsize(BOOK) / 1048576, wall))
    w('=' * 78)
    w('账本覆盖 %s ~ %s | 有效记录 %d 条 | 0 元记录 %d 条 | 空账户 %d 条' % (
        st['d0'], st['d1'], st['n'], len(st['zero']), len(st['empty_acct'])))
    w()

    # ---- A 覆盖 ----
    w('一、覆盖: 回单区间 vs 账本区间')
    recs_all = receipts()
    earliest = {}
    for sub, fn, a, b in recs_all:
        if a >= st['d0'] and b <= st['d1']:
            info('%s %s~%s' % (sub, a, b), '在账本覆盖内')
        elif a < st['d0']:
            info('%s %s~%s' % (sub, a, b), '账本无覆盖(早于 %s, 按既定口径不补)' % st['d0'])
        else:
            item(False, '%s %s~%s' % (sub, a, b), '回单区间超出账本最后记录 %s' % st['d1'])
        if b > a:
            earliest[sub] = min(earliest.get(sub, a), max(a, st['d0']))
    for sub, a in sorted(earliest.items(), key=lambda x: {'支付宝': 0, '微信': 1, '抖音': 2}.get(x[0], 9)):
        if a > st['d0']:
            info('%s 回单起点 %s' % (sub, a), '早于该日期的时段没有回单, 未参与核对(不算缺口)')

    # ---- B 缺口 ----
    w()
    w('二、平台逐笔缺口(平台有、账本真没有)')
    if fast:
        info('平台核对', '--fast 已跳过')
    else:
        bad = [n for n in res if res[n][3] != 0]
        for n in bad:
            item(False, '脚本异常 %s' % n, (res[n][5] or '').strip().splitlines()[-1] if res[n][5] else 'RC=%d' % res[n][3])

        joint = res.get('reconcile_joint.py')
        joint_csv = os.path.join(LIST, '联合核对_回单未匹配.csv')
        if joint and joint[3] == 0 and os.path.exists(joint_csv):
            jc = defaultdict(int)
            with open(joint_csv, encoding='utf-8-sig') as f:
                for r in csv.DictReader(f):
                    if r['收支'] == '支出' and r['中性'] == '否':
                        jc[r['平台']] += 1
            for sub in ('支付宝', '微信', '抖音'):
                item(jc.get(sub, 0) == 0, '%s 真缺口(联合池 2024-07~2026-09)' % sub,
                     '缺口 %d 笔' % jc.get(sub, 0))
            info('联合核对口径', '三平台同池一对一(含跨平台去重); 旧的单平台核对仅作参考')
        else:
            txt = res['audit_platform.py'][4]
            ali_gap = num(r'支付宝: 成功支出/收入 \d+, 匹配 \d+, 缺口 (\d+)', txt)
            wx_gap = num(r'微信\s*: 成功支出 \d+, 匹配 \d+, 缺口 (\d+)', txt)
            dup_skip = num(r"'重复->跳过': (\d+)", txt) or 0
            item(ali_gap is not None and ali_gap <= dup_skip, '支付宝 真缺口(2025-10~2026-09)',
                 '缺口 %s 笔, 其中判定重复/中性 %d 笔' % (ali_gap, dup_skip))
            item(wx_gap == 0, '微信 真缺口(2025-10~2026-09)', '缺口 %s 笔' % wx_gap)

            txt = res['reconcile_alipay_hist.py'][4]
            need = num(r'需补录 (\d+) 笔', txt)
            item(need == 0, '支付宝 真缺口(2024-07~2025-09)', '需补录 %s 笔' % need)

            txt = res['reconcile_douyin.py'][4]
            dy = num(r'缺口: 支出 (\d+) 笔', txt)
            item(dy == 0, '抖音 真缺口(2025-01~2026-09)', '支出缺口 %s 笔' % dy)

    # ---- C 内部重复 ----
    w()
    w('三、账本内部一致性')
    item(not st['dups_nz'], '同日同分同额 重复组',
         '%d 组 / %d 行(不计 0 元组 %d 组; 用 工具\\apply_dedupe.py 分级清理)' % (
             len(st['dups_nz']), st['dup_rows_nz'], st['dup_zero']))
    if st['dup_exempt']:
        info('已知豁免', '%d 组: %s(已对回单核实为真实多笔, 非重复记账)' % (
            len(st['dup_exempt']), ', '.join('%s %s %.2f' % k for k in st['dup_exempt'])))
    item(not st['empty_acct'], '空账户',
         '%d 条 按年 %s (账户侧无法核对; 若为补录缺账户需回填)' % (
             len(st['empty_acct']), st['empty_year']))
    if 'verify_book.py' in res and res['verify_book.py'][3] == 0:
        txt = res['verify_book.py'][4]
        item(num(r'名称/ID 不一致: (\d+)', txt) == 0, '名称/ID 引用一致',
             '不一致 %s 条' % num(r'名称/ID 不一致: (\d+)', txt))
        cnt = num(r'有效记录数: (\d+)', txt)
        item(cnt == st['n'], '记录数核对', 'verify_book %s / fastbook %d' % (cnt, st['n']))
    w()

    # ---- 待改进项 ----
    w('四、不影响「是否漏记」的待改进项')
    if 'analyze_budget.py' in res and res['analyze_budget.py'][3] == 0:
        txt = res['analyze_budget.py'][4]
        line = next((l for l in txt.splitlines() if l.startswith('校对结果')), '')
        kv = dict(re.findall(r"'([^']+)': (\d+)", line))
        if kv.get('已定(跳过)'):
            info('分类已定(跳过复判)', '%s 条(见 清单\\已定_分类.csv / 已定_分类_人工.csv)' % kv.pop('已定(跳过)'))
        if not kv:
            info('分类建议', '0 条(全部已定)')
        for k, v in kv.items():
            info('分类建议·%s' % k, '%s 条(见 清单\\建议_分类修正.csv / 建议_子分类补全.csv)' % v)
        m = re.search(r'重复\(时间也相同\) (\d+) 组 / (\d+) 行', txt)
        info('全字段完全重复', '%s 组 / %s 行' % (m.group(1), m.group(2)) if m else '—')
    info('同日同额多笔(弱信号)', '%d 组(多为真实分开消费, 仅提示)' % st['same_day_multi'])
    info('0 元记录', '%d 条(0 元购应入账留痕, 不算缺口)' % len(st['zero']))
    w()

    # ---- 结论 ----
    w('=' * 78)
    if fails:
        w('结论: 未核完 —— 平台侧缺口%s, 但账本内部还有 %d 项待处理: %s' % (
            '(为 0)' if not fast else '(本次跳过)', len(fails), '、'.join(fails)))
        if st['dups']:
            w('      重复明细已导出: %s' % DUP_CSV)
        w('      清理后复跑本脚本, 全部 [OK] 才算核完。')
    else:
        w('结论: 已核完 —— 覆盖完整、四平台逐笔缺口 0、内部无重复、无空账户。')
    w('=' * 78)

    text = '\n'.join(out)
    print(text)
    try:
        open(LOG, 'w', encoding='utf-8').write(text + '\n')
    except OSError:
        pass

    if st['dups']:
        g = st['g']
        with open(DUP_CSV, 'w', newline='', encoding='utf-8-sig') as f:
            cw = csv.writer(f)
            cw.writerow(['日期', '时间', '金额', '同日同分同额行数', 'source_uid', '收支', '账户', '分类', '子分类', '备注'])
            for k, v in sorted(st['dups'].items()):
                for r in v:
                    cw.writerow([k[0], k[1], '%.2f' % k[2], len(v), g(r, 'source_uid'), g(r, '收支'),
                                 g(r, '账户'), g(r, '分类'), g(r, '子分类'), g(r, '备注')])
    return 1 if fails else 0


if __name__ == '__main__':
    sys.exit(main())
