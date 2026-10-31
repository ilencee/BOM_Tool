# -*- coding: utf-8 -*-
r"""一次性优化: 把 工具/*.py 里的"全量重压缩写回"改成"仅 xml/rels 压缩, 媒体直存"。

原写法对 146MB 带图账本每次写回要解压+重压缩 146MB(实测 12.5s); 改后 ~0.8-1.7s。
改前自动备份到 工具/_bak_speedup/。只动两处, 不改业务逻辑:
  1) zipfile.ZipFile(x, 'w', zipfile.ZIP_DEFLATED)  ->  zipfile.ZipFile(x, 'w')
  2) zi.compress_type = item.compress_type           ->  xml/rels 才 deflate, 其余 STORED
"""
import os, re, shutil, glob
TOOLS = os.path.dirname(os.path.abspath(__file__))
BAK = os.path.join(TOOLS, '_bak_speedup')
os.makedirs(BAK, exist_ok=True)

R1 = re.compile(r"'w'\s*,\s*zipfile\.ZIP_DEFLATED")
S1 = "'w'"
R2 = re.compile(r"zi\.compress_type\s*=\s*item\.compress_type")
S2 = ("zi.compress_type = zipfile.ZIP_DEFLATED if item.filename.endswith(('.xml', '.rels')) "
      "else zipfile.ZIP_STORED")

skip = {'fastbook.py', '_speedup_io.py'}
done = []
for p in sorted(glob.glob(os.path.join(TOOLS, '*.py'))):
    name = os.path.basename(p)
    if name in skip or name.startswith('_bench') or name.startswith('_check'):
        continue
    src = open(p, encoding='utf-8').read()
    if 'zipfile.ZIP_DEFLATED' not in src:
        continue
    n1, n2 = len(R1.findall(src)), len(R2.findall(src))
    if not (n1 and n2):
        print('  [跳过·写法不同] %-28s 命中 R1=%d R2=%d' % (name, n1, n2))
        continue
    new = R2.sub(S2, R1.sub(S1, src))
    if new == src:
        continue
    shutil.copy2(p, os.path.join(BAK, name))
    open(p, 'w', encoding='utf-8', newline='').write(new)
    done.append((name, n1, n2))

print('已优化 %d 个脚本 (备份在 工具/_bak_speedup/):' % len(done))
for name, n1, n2 in done:
    print('   %-28s 替换 %d+%d 处' % (name, n1, n2))
