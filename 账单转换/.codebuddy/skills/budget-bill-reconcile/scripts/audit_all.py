# -*- coding: utf-8 -*-
r"""校对总控: 一条命令并行跑完全部只读校对本, 汇总成一份结果。

以前的做法是逐个手跑 9 个脚本(串行 18.7s + 9 次工具调用 + 每次重新解析账本与平台单),
现在一次调用 ~5s 出全部结论。所有脚本都是只读的(只写 清单\*.csv 报告)。

用法:  python audit_all.py            # 全部
        python audit_all.py 账户 分类   # 只跑名字含这些关键词的
产出:  屏幕汇总 + 清单\校对日志_总控.txt(各脚本完整输出)
"""
import os, sys, time, subprocess, re
from concurrent.futures import ThreadPoolExecutor

sys.stdout.reconfigure(encoding='utf-8', errors='replace')   # 汇总里可能有 '−' 等 GBK 编不了的字符

def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d
BASE = os.environ.get('BUDGET_BASE') or _base_dir()
TOOLS, DATA, LIST = os.path.join(BASE, '工具'), os.path.join(BASE, '数据'), os.path.join(BASE, '清单')
BOOK = os.environ.get('BUDGET_BOOK') or os.path.join(DATA, '账本.xlsx')
PY = sys.executable
LOG = os.path.join(LIST, '校对日志_总控.txt')

# (脚本, 额外参数, 一句话说明)
JOBS = [
    ('audit_platform.py',      [],            '平台回单 vs 账本: 缺口/金额不符/账户归属'),
    ('check_alipay_account.py', [],           '支付宝账户归属专项'),
    ('check_monthly.py',       [],            '按月一致性'),
    ('reconcile_alipay.py',    [],            '支付宝逐笔核对'),
    ('reconcile_alipay_hist.py', [],          '支付宝历史区间逐笔核对(2024-07~2025-09)'),
    ('audit_direction.py',     [],            '收支方向核对(账本 vs 三平台回单)'),
    ('reconcile_wechat.py',    [],            '微信逐笔核对'),
    ('reconcile_douyin.py',    [],            '抖音逐笔核对(2025-01~2026-09)'),
    ('reconcile_monthly.py',   [],            '月度总额桥接(账本=平台+未匹配±关闭单)'),
    ('verify_book.py',         [],            '账本内部自检(金额/分类/引用一致性)'),
    ('_anchor2.py',            [],            '高置信账户冲突扫描'),
    ('analyze_budget.py',      [BOOK, LIST],  '全量分类校对(一级+子分类)-产出修正建议'),
]
HOT = ('缺口', '不符', '不一致', '未匹配', '差异', '异常', '重复', '总额', '合计', '冲突',
       '建议', '剩余', '记录数', '结论', '状态')
DEAD = ('warning', 'deprecat', 'Traceback', 'File "')


def run(job):
    name, args, why = job
    env = dict(os.environ, PYTHONIOENCODING='utf-8')
    t = time.perf_counter()
    try:
        r = subprocess.run([PY, name, *args], cwd=TOOLS, env=env, capture_output=True, timeout=900)
        dt = time.perf_counter() - t
        out = r.stdout.decode('utf-8', 'replace')
        err = r.stderr.decode('utf-8', 'replace')
        return name, why, dt, r.returncode, out, err
    except subprocess.TimeoutExpired:
        return name, why, time.perf_counter() - t, -9, '', '超时(900s)'


jobs = JOBS
if len(sys.argv) > 1:
    keys = sys.argv[1:]
    jobs = [j for j in JOBS if any(k in (j[0] + j[2]) for k in keys)]
    if not jobs:
        print('没有匹配的校对本; 可选: %s' % ', '.join(j[0] for j in JOBS))
        sys.exit(2)
t0 = time.perf_counter()
with ThreadPoolExecutor(max_workers=min(11, len(jobs))) as ex:
    res = list(ex.map(run, jobs))
wall = time.perf_counter() - t0

print('=' * 78)
print('校对总控 | 账本 %.2fMB | %d 个校对本并行 | 墙钟 %.1fs (串行合计 %.1fs)' % (
    os.path.getsize(BOOK) / 1048576, len(jobs), wall, sum(r[2] for r in res)))
print('=' * 78)
lines = []
for name, why, dt, rc, out, err in res:
    ok = 'OK ' if rc == 0 else 'RC=%d' % rc
    print('\n[%s] %-26s %5.1fs  %s' % (ok, name, dt, why))
    picked = []
    for ln in out.splitlines():
        s = ln.strip()
        if not s or any(d.lower() in s.lower() for d in DEAD):
            continue
        if any(h in s for h in HOT):
            picked.append(s)
    for s in picked[-8:]:
        print('   ' + s[:150])
    if rc != 0:
        e = [x for x in err.strip().splitlines() if x.strip()]
        print('   错误: ' + (e[-1][:150] if e else '(无 stderr)'))
    lines.append('\n%s %s (%.2fs)\n%s\n%s' % ('=' * 30, name, dt, out, err))
with open(LOG, 'w', encoding='utf-8') as f:
    f.write('校对总控 %s\n' % time.strftime('%Y-%m-%d %H:%M:%S'))
    f.writelines(lines)
print('\n完整输出: %s' % LOG)
bad = [r[0] for r in res if r[3] != 0]
print('状态: %d/%d 成功%s' % (len(res) - len(bad), len(res), ('  失败: ' + ', '.join(bad)) if bad else ''))
