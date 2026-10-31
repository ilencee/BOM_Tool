# -*- coding: utf-8 -*-
r"""把平台回单从 清单\ 迁到 回单\<平台>\ ，并同步改写所有引用（幂等）。

迁前:  清单\回单_支付宝_<起>-<止>.csv
       清单\回单_微信_<起>-<止>_导出<yyyymmdd>.xlsx
迁后:  回单\支付宝\回单_支付宝_<起>-<止>.csv
       回单\微信\回单_微信_<起>-<止>_导出<yyyymmdd>.xlsx

为什么要挪: 清单\ 里放的是核对产物（核对_/建议_/待办_/报告_），平台原始导出混在里面很难找。

用法:
    set "DRY=1" && python 工具\move_bills.py    # 只看计划
    python 工具\move_bills.py                    # 执行
"""
import os, sys, shutil

def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d
BASE = os.environ.get('BUDGET_BASE') or _base_dir()
SRC = os.path.join(BASE, '清单')
DST = os.path.join(BASE, '回单')
SKILL = os.path.join(BASE, '.codebuddy', 'skills', 'budget-bill-reconcile')
DRY = os.environ.get('DRY') == '1'
PLAT = [('回单_支付宝_', '支付宝'), ('回单_微信_', '微信')]

# ---------- 1. 迁移文件 ----------
plan = []
for fn in sorted(os.listdir(SRC)):
    for pre, plat in PLAT:
        if fn.startswith(pre) and fn.lower().endswith(('.csv', '.xlsx')):
            plan.append((os.path.join(SRC, fn), os.path.join(DST, plat, fn)))
            break
print('迁移计划 %d 个文件:' % len(plan))
for s, d in plan:
    print('  %s  ->  %s' % (os.path.relpath(s, BASE), os.path.relpath(d, BASE)))
if not DRY:
    for s, d in plan:
        os.makedirs(os.path.dirname(d), exist_ok=True)
        if os.path.exists(d):
            print('  已存在, 跳过: %s' % os.path.relpath(d, BASE))
            continue
        shutil.move(s, d)

# ---------- 2. 改写引用 ----------
REPL = [
    # 代码: os.path.join(LIST, '回单_xx') -> os.path.join(BASE, '回单', '<平台>', '回单_xx')
    ("os.path.join(LIST, '回单_支付宝_", "os.path.join(BASE, '回单', '支付宝', '回单_支付宝_"),
    ("os.path.join(LIST, '回单_微信_", "os.path.join(BASE, '回单', '微信', '回单_微信_"),
    ("os.path.join(BASE, '清单', '回单_支付宝_", "os.path.join(BASE, '回单', '支付宝', '回单_支付宝_"),
    ("os.path.join(BASE, '清单', '回单_微信_", "os.path.join(BASE, '回单', '微信', '回单_微信_"),
    # 文档/注释里的路径写法
    ('清单\\回单_支付宝_', '回单\\支付宝\\回单_支付宝_'),
    ('清单\\回单_微信_', '回单\\微信\\回单_微信_'),
    ('清单/回单_支付宝_', '回单/支付宝/回单_支付宝_'),
    ('清单/回单_微信_', '回单/微信/回单_微信_'),
]


def targets():
    out = []
    for d in (os.path.join(BASE, '工具'), os.path.join(SKILL, 'scripts'), os.path.join(SKILL, 'references')):
        if not os.path.isdir(d):
            continue
        for fn in sorted(os.listdir(d)):
            if fn.lower().endswith(('.py', '.md')):
                out.append(os.path.join(d, fn))
    p = os.path.join(SKILL, 'SKILL.md')
    if os.path.exists(p):
        out.append(p)
    return out


def skip(path):
    """本脚本自己、归档目录、历史改名映射都不碰（要么会自伤，要么是历史快照）。"""
    rel = os.path.relpath(path, BASE).replace('\\', '/')
    return ('/归档/' in rel or '改名' in rel or os.path.basename(rel) == 'move_bills.py')


changed = []
for p in targets():
    if skip(p):
        continue
    try:
        t = open(p, encoding='utf-8').read()
    except UnicodeDecodeError:
        print('  跳过(非 UTF-8): %s' % os.path.relpath(p, BASE))
        continue
    o = t
    for a, b in REPL:
        t = t.replace(a, b)
    if t != o:
        changed.append(p)
        if not DRY:
            open(p, 'w', encoding='utf-8', newline='').write(t)
print('\n改写引用 %d 个文件:' % len(changed))
for p in changed:
    print('  %s' % os.path.relpath(p, BASE))

# ---------- 3. 残留自检(仅执行后有意义) ----------
left = []
if DRY:
    print('\nDRY=1: 未改动任何文件（残留自检跳过）。')
    sys.exit(0)
for p in targets():
    if skip(p):
        continue
    try:
        t = open(p, encoding='utf-8').read()
    except UnicodeDecodeError:
        continue
    if 'os.path.join(LIST, \'回单_' in t or "清单\\回单_" in t or '清单/回单_' in t:
        left.append(p)
print('\n残留引用(未改写): %s' % ([os.path.relpath(p, BASE) for p in left] or '无'))
