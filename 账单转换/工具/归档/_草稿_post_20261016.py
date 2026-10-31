# -*- coding: utf-8 -*-
"""检查补录后产生的校对意见"""
import csv
BASE = r'd:\86249\Desktop\账单转换'
out = []
fx = list(csv.reader(open(BASE + r'\_tmp\\修正建议.csv'.replace('\\', '/'), encoding='utf-8-sig'))) if False else None
# 重新生成到临时目录太麻烦, 直接读上次输出(已删). 改为重新跑分析到 _tmp
import subprocess, os
os.makedirs(BASE + r'\_tmp', exist_ok=True)
subprocess.run(['python', BASE + r'\工具\analyze_budget.py', BASE + r'\数据\Budget_final_2024H2起.xlsx', BASE + r'\_tmp'],
               capture_output=True)
fx = list(csv.reader(open(BASE + r'\_tmp\修正建议.csv', encoding='utf-8-sig')))[1:]
dup = list(csv.reader(open(BASE + r'\_tmp\疑似重复.csv', encoding='utf-8-sig')))[1:]
out.append('== 修正建议 %d 条 ==' % len(fx))
for r in fx:
    out.append('  %s %8s %s/%s -> %s/%s | %s | %s' % (
        r[1], r[3], r[4], r[5] or '-', r[7], r[8] or '-', r[6][:34], r[10]))
out.append('')
out.append('== 疑似重复 %d 组 ==' % len(dup))
for r in dup:
    out.append('  %s %s %s x%s %s %s %s' % (r[0], r[1][:20], r[2], r[6], r[4], r[5], r[7]))
open(BASE + r'\_post.txt', 'w', encoding='utf-8').write('\n'.join(out))
print('done')
