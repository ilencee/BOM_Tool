# -*- coding: utf-8 -*-
r"""文件命名优化(2026-10-17): 数据/清单/根目录 统一改成「中文短名 + 日期/来源」,
并把 工具\ + skill 副本 + 记忆文件 里的旧路径引用一起重写。

用法:  set DRY=1 && python rename_files.py    # 只看计划
        python rename_files.py                 # 执行

设计:
- MAP: 真实搬迁 (旧相对路径 -> 新相对路径)
- REF: 代码/文档里的字符串替换 (旧 basename -> 新 basename), 按长度降序执行避免子串误伤
- BAK: 备份路径是 `BOOK + '.bak_xxx'` 拼出来的, 用正则做表达式级替换
- 文本文件按各自原编码回写(GBK/UTF-8/BOM 自适应), 只改 .py/.md/.txt
"""
import os, re, csv, sys, codecs

DRY = os.environ.get('DRY') == '1'
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
def _base_dir():
    d = os.path.dirname(os.path.abspath(__file__))
    while os.path.dirname(d) != d and not (os.path.isdir(os.path.join(d, '数据')) and os.path.isdir(os.path.join(d, '工具'))):
        d = os.path.dirname(d)
    return d
BASE = os.environ.get('BUDGET_BASE') or _base_dir()
D = os.path.join(BASE, '数据')
L = os.path.join(BASE, '清单')
T = os.path.join(BASE, '工具')
REP = os.path.join(BASE, '报告')

# ---------------------------------------------------------------- 1. 搬迁映射
MAP = [
    # --- 数据\ 在用账本 + 备份 + 历史 + 导入模板 ---
    (r'数据\Budget_final_2024H2起.xlsx', r'数据\账本.xlsx'),
    (r'数据\Budget_final_2024H2起.xlsx.bak_audit2_20261017', r'数据\备份\账本_20261017_轮2账户校正前_含照片.xlsx'),
    (r'数据\Budget_final_2024H2起.xlsx.bak_audit_20261016', r'数据\备份\账本_20261016_二次核对落盘前.xlsx'),
    (r'数据\Budget_final_2024H2起.xlsx.bak_alipay_cents_20261016', r'数据\备份\账本_20261016_支付宝小额补录前.xlsx'),
    (r'数据\Budget_final_2024H2起.xlsx.bak_cents_20261016', r'数据\备份\账本_20261016_微信零头补录前.xlsx'),
    (r'数据\Budget_final_2024H2起.xlsx.bak_wechat_20261016', r'数据\备份\账本_20261016_微信核对落盘前.xlsx'),
    (r'数据\Budget_final_2024H2起.xlsx.bak_20261016', r'数据\备份\账本_20261016_早期版本_2150条.xlsx'),
    (r'数据\Budget_final.xlsx', r'数据\账本_历史_秒级去重_2625条.xlsx'),
    (r'数据\Budget_fixed.xlsx', r'数据\账本_历史_分类修正_2792条.xlsx'),
    (r'Budget.xlsx', r'数据\账本_历史_原始导出_2792条.xlsx'),
    (r'BudgetImportTemplate.xlsx', r'数据\账本导入模板.xlsx'),
    (r'Budget_import.xlsx', r'数据\账本导入_生成.xlsx'),
    # --- 清单\ 原始回单 ---
    (r'清单\支付宝交易明细(20251001-20260930).csv', r'回单\支付宝\回单_支付宝_20251001-20260930.csv'),
    (r'清单\微信支付账单流水文件(20251001-20260930)_20261016213409.xlsx',
     r'回单\微信\回单_微信_20251001-20260930_导出20261016.xlsx'),
    # --- 清单\ audit_platform 产出 ---
    (r'清单\audit_分类核对_写前.csv', r'清单\核对_分类复判_改前.csv'),
    (r'清单\audit_分类核对.csv', r'清单\核对_分类复判.csv'),
    (r'清单\audit_缺口判定_写前.csv', r'清单\核对_缺口判定_改前.csv'),
    (r'清单\audit_缺口判定.csv', r'清单\核对_缺口判定.csv'),
    (r'清单\audit_账户归属_写前.csv', r'清单\核对_账户归属_改前.csv'),
    (r'清单\audit_账户归属.csv', r'清单\核对_账户归属.csv'),
    (r'清单\audit_时间不一致_支付宝_写前.csv', r'清单\核对_时间不一致_支付宝_复判_改前.csv'),
    (r'清单\audit_时间不一致_支付宝.csv', r'清单\核对_时间不一致_支付宝_复判.csv'),
    (r'清单\audit_时间不一致_微信_写前.csv', r'清单\核对_时间不一致_微信_复判_改前.csv'),
    (r'清单\audit_时间不一致_微信.csv', r'清单\核对_时间不一致_微信_复判.csv'),
    (r'清单\audit_汇总_写前.txt', r'清单\报告_核对汇总_改前.txt'),
    (r'清单\audit_汇总.txt', r'清单\报告_核对汇总.txt'),
    # --- 清单\ reconcile_alipay ---
    (r'清单\核对_已匹配明细.csv', r'清单\核对_已匹配_支付宝.csv'),
    (r'清单\核对_支付宝有账本无.csv', r'清单\核对_平台有账本无_支付宝.csv'),
    (r'清单\核对_账本有支付宝无.csv', r'清单\核对_账本有平台无_支付宝.csv'),
    (r'清单\核对_时间不一致.csv', r'清单\核对_时间不一致_支付宝.csv'),
    (r'清单\核对报告.txt', r'清单\报告_支付宝核对.txt'),
    # --- 清单\ reconcile_wechat ---
    (r'清单\核对_已匹配明细_微信.csv', r'清单\核对_已匹配_微信.csv'),
    (r'清单\核对_微信有账本无.csv', r'清单\核对_平台有账本无_微信.csv'),
    (r'清单\核对_账本有微信无.csv', r'清单\核对_账本有平台无_微信.csv'),
    (r'清单\核对报告_微信.txt', r'清单\报告_微信核对.txt'),
    # --- 清单\ reconcile_monthly ---
    (r'清单\月度对账_总额.csv', r'清单\核对_月度_总额.csv'),
    (r'清单\月度对账_按账户.csv', r'清单\核对_月度_按账户.csv'),
    (r'清单\月度对账_未归账户明细.csv', r'清单\核对_月度_未归账户明细.csv'),
    (r'清单\月度对账_账本未匹配明细.csv', r'清单\核对_月度_账本未匹配明细.csv'),
    (r'清单\月度对账_账本对应关闭单明细.csv', r'清单\核对_月度_账本对应关闭单明细.csv'),
    (r'清单\月度对账_平台未匹配明细.csv', r'清单\核对_月度_平台未匹配明细.csv'),
    (r'清单\月度对账_报告.txt', r'清单\报告_月度对账.txt'),
    # --- 清单\ check_* 产出 ---
    (r'清单\_月度核对.txt', r'清单\核对_月度累计.txt'),
    (r'清单\_支付宝子账户核对.txt', r'清单\核对_支付宝子账户.txt'),
    # --- 清单\ analyze_budget 产出 ---
    (r'清单\修正建议.csv', r'清单\建议_分类修正.csv'),
    (r'清单\补全建议.csv', r'清单\建议_子分类补全.csv'),
    (r'清单\越界子分类.csv', r'清单\建议_越界子分类.csv'),
    (r'清单\疑似重复_修正前.csv', r'清单\待办_疑似重复_改前.csv'),
    (r'清单\疑似重复.csv', r'清单\待办_疑似重复.csv'),
    (r'清单\同日多笔_非重复.csv', r'清单\核对_同日多笔_非重复.csv'),
    (r'清单\同时秒同额_待确认.csv', r'清单\待办_同秒同额_待确认.csv'),
    (r'清单\删除清单_秒级规则.csv', r'清单\待办_按秒级规则删除.csv'),
    (r'清单\待手工处理_退款记录.csv', r'清单\待办_退款记录.csv'),
    # --- 清单\ 改动日志 ---
    (r'清单\核对_改动日志_二次核对.csv', r'清单\改动日志_二次核对.csv'),
    (r'清单\核对_改动日志_支付宝小额.csv', r'清单\改动日志_支付宝小额.csv'),
    (r'清单\核对_改动日志_零头.csv', r'清单\改动日志_微信零头.csv'),
    (r'清单\核对_改动日志_微信.csv', r'清单\改动日志_微信核对.csv'),
    (r'清单\核对_改动日志.csv', r'清单\改动日志_分类更正.csv'),
    (r'清单\修正日志.csv', r'清单\改动日志_分类修正.csv'),
    # --- 清单\ 报告 ---
    (r'清单\二次核对变更报告.md', r'清单\报告_二次核对变更_20261016.md'),
    (r'清单\变更_微信现金改标支付宝.md', r'清单\报告_微信现金改标支付宝_20261016.md'),
    (r'清单\变更报告.md', r'清单\报告_分类变更_20261016.md'),
    (r'清单\照片剥离报告_20261017.md', r'清单\报告_照片剥离_20261017.md'),
    (r'清单\校对总控_日志.txt', r'清单\校对日志_总控.txt'),
    # --- 报告\ ---
    (r'报告\分类校对报告.txt', r'报告\分类校对.txt'),
    # --- 归档: 根目录重复 csv(旧版) 与 临时产物 ---
    (r'修正建议.csv', r'清单\归档\建议_分类修正_旧版20261016.csv'),
    (r'补全建议.csv', r'清单\归档\建议_子分类补全_旧版20261016.csv'),
    (r'越界子分类.csv', r'清单\归档\建议_越界子分类_旧版20261016.csv'),
    (r'疑似重复.csv', r'清单\归档\待办_疑似重复_旧版20261016.csv'),
    (r'_closed.txt', r'清单\归档\核对_关闭退款明细_20261016.txt'),
    (r'_deep.txt', r'清单\归档\核对_缺口深挖_20261016.txt'),
    (r'_post.txt', r'清单\归档\建议_分类修正_草稿_20261016.txt'),
    (r'_tpl.txt', r'清单\归档\参考_字段模板_20261016.txt'),
    (r'清单\_r.txt', r'清单\归档\核对_快速统计_20261016.txt'),
    (r'_e.txt', r'工具\归档\_错误输出_20261016.txt'),
    (r'_err.txt', r'工具\归档\_错误输出_详细_20261016.txt'),
    (r'_post.py', r'工具\归档\_草稿_post_20261016.py'),
    (r'_tpl.py', r'工具\归档\_草稿_模板_20261016.py'),
    (r'工具\_bak_speedup', r'工具\归档\_speedup前脚本_20261017'),
]

# ------------------------------------------------- 2. 文本引用替换(按长度降序)
REF = [
    ('Budget_final_2024H2起.xlsx', '账本.xlsx'),
    ('Budget_final.xlsx', '账本_历史_秒级去重_2625条.xlsx'),
    ('Budget_fixed.xlsx', '账本_历史_分类修正_2792条.xlsx'),
    ('BudgetImportTemplate.xlsx', '账本导入模板.xlsx'),
    ('Budget_import.xlsx', '账本导入_生成.xlsx'),
    ('Budget.xlsx', '账本_历史_原始导出_2792条.xlsx'),   # 长度降序排最后, 不会误伤上面几个
]

# 特殊: 根目录 Budget.xlsx 搬到 数据\, 单独处理这两处引用
SPECIAL = [
    (r"os\.path\.join\(BASE,\s*'Budget\.xlsx'\)",
     "os.path.join(DATA, '账本_历史_原始导出_2792条.xlsx')"),
    (r"sys\.argv\[1\] if len\(sys\.argv\)\s*>\s*1 else 'Budget\.xlsx'",
     "sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), '数据', '账本.xlsx')"),
]
for old, new in MAP:
    ob, nb = os.path.basename(old), os.path.basename(new)
    # 归档类搬迁不进 REF: 根目录那几个是旧版草稿, 代码里应指向 清单\ 的规范名
    if ob != nb and not (old == 'Budget.xlsx') and '归档' not in new:
        REF.append((ob, nb))
REF += [   # 根目录重复 csv: 代码引用统一指向 清单\ 的规范名
    ('修正建议.csv', '建议_分类修正.csv'),
    ('补全建议.csv', '建议_子分类补全.csv'),
    ('越界子分类.csv', '建议_越界子分类.csv'),
    ('疑似重复.csv', '待办_疑似重复.csv'),
]
REF = sorted(set(REF), key=lambda x: -len(x[0]))

# 备份路径: 代码里是 BOOK/REAL + '.bak_xxx' 拼出来的 -> 表达式级替换
BAKREF = [
    (r"os\.path\.basename\(BOOK\)\s*\+\s*'\.bak_wechat_20261016'",
     "'账本_20261016_微信核对落盘前.xlsx'"),
    (r"(?:BOOK|REAL)\s*\+\s*'\.bak_audit2_20261017'",
     "os.path.join(DATA, '备份', '账本_20261017_轮2账户校正前_含照片.xlsx')"),
    (r"(?:BOOK|REAL)\s*\+\s*'\.bak_audit_20261016'",
     "os.path.join(DATA, '备份', '账本_20261016_二次核对落盘前.xlsx')"),
    (r"(?:BOOK|REAL)\s*\+\s*'\.bak_alipay_cents_20261016'",
     "os.path.join(DATA, '备份', '账本_20261016_支付宝小额补录前.xlsx')"),
    (r"(?:BOOK|REAL)\s*\+\s*'\.bak_cents_20261016'",
     "os.path.join(DATA, '备份', '账本_20261016_微信零头补录前.xlsx')"),
    (r"(?:BOOK|REAL)\s*\+\s*'\.bak_wechat_20261016'",
     "os.path.join(DATA, '备份', '账本_20261016_微信核对落盘前.xlsx')"),
]

# 备份路径的整条 os.path.join(DATA, 'xxx.bak_...') 写法 + 文档里的正斜杠写法
BAKPATH = [
    (r"os\.path\.join\((?:DATA|BASE,\s*'数据'),\s*'Budget_final_2024H2起\.xlsx\.bak_audit2_20261017'\)",
     "os.path.join(DATA, '备份', '账本_20261017_轮2账户校正前_含照片.xlsx')"),
    (r"os\.path\.join\((?:DATA|BASE,\s*'数据'),\s*'Budget_final_2024H2起\.xlsx\.bak_audit_20261016'\)",
     "os.path.join(DATA, '备份', '账本_20261016_二次核对落盘前.xlsx')"),
    (r"os\.path\.join\((?:DATA|BASE,\s*'数据'),\s*'Budget_final_2024H2起\.xlsx\.bak_20261016'\)",
     "os.path.join(DATA, '备份', '账本_20261016_早期版本_2150条.xlsx')"),
    (r"数据/Budget_final_2024H2起\.xlsx\.bak_audit_20261016",
     "数据/备份/账本_20261016_二次核对落盘前.xlsx"),
]

TEXT_EXTS = ('.py', '.md', '.txt')

# 旧名是新名的子串的条目(如 越界子分类.csv ⊂ 建议_越界子分类.csv) -> 做带边界的替换
AMBIG = {o for o, _ in REF if any(o != n2 and o in n2 for _, n2 in REF)}
# 修掉本脚本上一版非幂等运行造成的双前缀
REPAIR = [(r'建议_建议_', '建议_'), (r'待办_待办_', '待办_')]


def read_text(p):
    b = open(p, 'rb').read()
    if b[:3] == codecs.BOM_UTF8:
        return b.decode('utf-8-sig'), 'utf-8-sig'
    try:
        return b.decode('utf-8'), 'utf-8'
    except UnicodeDecodeError:
        pass
    try:
        return b.decode('gbk'), 'gbk'
    except UnicodeDecodeError:
        return None, None


def main():
    # 0) 目标目录
    for d in [os.path.join(D, '备份'), os.path.join(L, '归档'), os.path.join(T, '归档')]:
        if not DRY:
            os.makedirs(d, exist_ok=True)

    # 1) 搬迁
    moved, missing = [], []
    for old, new in MAP:
        so, do = os.path.join(BASE, old), os.path.join(BASE, new)
        if not os.path.exists(so):
            if os.path.exists(do):
                moved.append((old, new, '已就位'))
            else:
                missing.append(old)
            continue
        size = os.path.getsize(so) / 1048576      # 必须在搬之前取, 搬完原路径就没了
        if not DRY:
            os.replace(so, do)
        moved.append((old, new, '%.1fMB' % size))
    print('搬迁 %d 项%s' % (len(moved), '(DRY)' if DRY else ''))
    if missing:
        print('!! 未找到 %d 项: %s' % (len(missing), missing))

    # 2) 重写引用
    targets = []
    for root, dirs, files in os.walk(BASE):
        dirs[:] = [x for x in dirs if x not in ('_cache', '_speedup前脚本_20261017', '归档')]
        for f in files:
            if f.endswith(TEXT_EXTS) and f != 'rename_files.py':   # 本脚本自身保留旧名作映射记录
                targets.append(os.path.join(root, f))
    for extra in [r'C:\Users\86249\.codebuddy\projects\d-86249-Desktop-账单转换\memory']:
        if os.path.isdir(extra):
            for f in os.listdir(extra):
                if f.endswith('.md'):
                    targets.append(os.path.join(extra, f))

    hits = {}
    for p in targets:
        txt, enc = read_text(p)
        if txt is None:
            continue
        new = txt
        # 顺序: 备份表达式/整路径 -> 通用字符串替换(lambda: 替换串按字面量, 不当正则模板)
        for pat, rep in SPECIAL + BAKPATH + BAKREF:
            new, n = re.subn(pat, lambda m, r=rep: r, new)
            if n:
                hits[os.path.basename(p)] = hits.get(os.path.basename(p), 0) + n
        for pat, rep in REPAIR:      # 修掉上一版脚本非幂等造成的双前缀
            new, n = re.subn(pat, lambda m, r=rep: r, new)
            if n:
                hits[os.path.basename(p)] = hits.get(os.path.basename(p), 0) + n
        for old, rep in REF:
            if old in AMBIG:
                # 旧名是新名的子串(越界子分类.csv ⊂ 建议_越界子分类.csv): 加边界防止二次加前缀
                new, n = re.subn(r'(?<!_)' + re.escape(old), lambda m, r=rep: r, new)
                if n:
                    hits[os.path.basename(p)] = hits.get(os.path.basename(p), 0) + n
            elif old in new:
                hits[os.path.basename(p)] = hits.get(os.path.basename(p), 0) + new.count(old)
                new = new.replace(old, rep)
        if new != txt and not DRY:
            open(p, 'wb').write(new.encode(enc))
    print('重写引用 %d 个文件, 共 %d 处:' % (len(hits), sum(hits.values())))
    for k, v in sorted(hits.items(), key=lambda x: -x[1])[:14]:
        print('   %-30s %d' % (k, v))

    # 3) 映射表落盘
    out = os.path.join(REP, '改名映射_20261017.csv')
    if not DRY:
        with open(out, 'w', newline='', encoding='utf-8-sig') as f:
            w = csv.writer(f)
            w.writerow(['旧路径', '新路径', '说明'])
            for old, new, note in moved:
                w.writerow([old, new, note])
        print('映射表:', out)

    # 4) 残留自检
    if DRY:
        print('DRY=1: 跳过残留自检(未真正写入)')
        return
    resid = []
    for p in targets:
        txt, _ = read_text(p)
        if txt is None:
            continue
        for old, _ in REF:
            if old in txt and old not in AMBIG:
                resid.append((os.path.basename(p) + ' @ ' + ('记忆' if p.startswith('C:') else '项目'), old))
    if resid:
        print('!! 仍有旧名残留 %d 处: %s' % (len(resid), resid[:10]))
    else:
        print('残留自检: 0 处 ✔')


if __name__ == '__main__':
    main()
