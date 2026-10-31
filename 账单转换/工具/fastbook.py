"""Fast xlsx sheet reader (lxml direct XML + 内容指纹缓存) -- 替代慢的 openpyxl 读账本。

API:
    read_sheet(path, name, keep_names=None, cache=True) -> list[list]
        rows of cells (column-index aligned). keep_names: header names (from
        row 0) whose columns to keep for data rows (others left None). Row 0 全读。

        缓存: 以 (sheet XML 的 CRC + sharedStrings 的 CRC) 为键, 解析结果落
        `工具/_cache/<hash>.pkl`。同一账本重复读 ~1.5s → ~0.05s; 文件一改 CRC
        就变, 自动重解析, 不会读到旧数据。`FASTBOOK_CACHE=0` 或 cache=False 关掉。

    save_xlsx(path, replace, out_path=None, drop=()) -> out_path
        rewrite the package with {zip内路径: 新字节} 替换, 其余条目原样复制。
        只有 .xml/.rels 重新压缩, 媒体(jpg/png...)按原始字节直存 —— 对
        146MB 带图账本, 写回从 ~12.5s 降到 ~1.5s (代价: 产物略大, 因图片
        本身已压缩, deflate 只省 ~2%)。日常改数据一律用它, 别手写 writestr。
"""
import hashlib
import os
import pickle
import zipfile
import zlib
from lxml import etree

NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
RNS = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
PRNS = '{http://schemas.openxmlformats.org/package/2006/relationships}'

# 预拼标签: 原来每次 find(NS+'v') 都要拼一次字符串, 118k 单元格是笔真实开销
_C = NS + 'c'
_ROW = NS + 'row'
_SD = NS + 'sheetData'
_V = NS + 'v'
_IS = NS + 'is'
_T = NS + 't'
_SI = NS + 'si'
_SHEET = NS + 'sheet'
_REL = PRNS + 'Relationship'
_SHEET_XML = 'xl/workbook.xml'
_SHEET_RELS = 'xl/_rels/workbook.xml.rels'
_SHARED = 'xl/sharedStrings.xml'

CACHE_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), '_cache')
CACHE_ENABLED = os.environ.get('FASTBOOK_CACHE', '1') != '0'
_CACHE_V = 3


def _colidx(ref):
    """'A1'->0, 'Z9'->25, 'BA4'->52 (手写解析; 省掉 18278 项字典的 import 建表 ~0.13s)"""
    n = 0
    for ch in ref:
        o = ord(ch)
        if o < 65:          # '0'-'9' 比 'A' 小 → 列字母结束
            break
        n = n * 26 + o - 64
    return n - 1


def _sheet_target(z, name):
    wb = etree.fromstring(z.read(_SHEET_XML))
    rid = None
    for sh in wb.iter(_SHEET):
        if sh.get('name') == name:
            rid = sh.get(RNS + 'id')
            break
    if rid is None:
        raise KeyError('sheet not found: ' + name)
    rels = etree.fromstring(z.read(_SHEET_RELS))
    for rel in rels.iter(_REL):
        if rel.get('Id') == rid:
            t = (rel.get('Target') or '').lstrip('/')
            return t if t.startswith('xl/') else 'xl/' + t
    raise KeyError('rel not found: ' + rid)


def _shared_from_bytes(raw):
    if not raw:
        return []
    ss = etree.fromstring(raw)
    return [''.join(t.text or '' for t in si.iter(_T)) for si in ss.iter(_SI)]


def read_shared(z):
    return _shared_from_bytes(z.read(_SHARED) if _SHARED in z.namelist() else None)


def _cell_value(c, t, shared):
    if t == 'inlineStr':
        is_ = c.find(_IS)
        if is_ is None:
            return None
        ts = is_.findall(_T)
        return ts[0].text if len(ts) == 1 else ''.join(x.text or '' for x in ts)
    v = c.find(_V)
    if v is None or v.text is None:
        return None
    if t == 's':
        return shared[int(v.text)] if shared else None
    if t == 'b':
        return (v.text == '1')
    if t == 'str':
        return v.text
    try:
        f = float(v.text)
        return int(f) if f.is_integer() else f
    except ValueError:
        return v.text


def _parse_rows(raw, shared, keep_names=None):
    """整张 sheet -> rows。keep_names 给定时, 非保留列直接不取值(置 None),
    与旧实现一致 —— 冷读也能省掉 ~45/53 列的取值开销。"""
    root = etree.fromstring(raw)
    sd = root.find(_SD)
    out = []
    if sd is None:
        return out
    keep = None
    for ri, row in enumerate(sd.iter(_ROW)):
        cells = row.findall(_C)
        if not cells:
            out.append([])
            continue
        maxci = 0
        for c in cells:
            ci = _colidx(c.get('r') or 'A1')
            if ci > maxci:
                maxci = ci
        vals = [None] * (maxci + 1)
        n = len(vals)
        for c in cells:
            ref = c.get('r')
            if ref is None:
                continue
            ci = _colidx(ref)
            if ci >= n:
                continue
            if ri > 0 and keep is not None and ci not in keep:
                continue
            vals[ci] = _cell_value(c, c.get('t'), shared)
        if ri == 0:
            names = {}
            for k, v in enumerate(vals):
                if v is not None:
                    names[str(v)] = k
            if keep_names:
                keep = set(names[nm] for nm in keep_names if nm in names)
        out.append(vals)
    return out


def _cache_key(raw, shared_raw, keep_names=None):
    ks = ','.join(sorted(keep_names)) if keep_names else ''
    return '%d:%d:%d:%d:%s' % (_CACHE_V, len(raw), zlib.crc32(raw),
                               zlib.crc32(shared_raw or b''), ks)


def _cache_path(path, name, keep_names=None):
    ks = ','.join(sorted(keep_names)) if keep_names else ''
    h = hashlib.md5(('%s#%s#%s' % (os.path.abspath(path), name, ks)).encode('utf-8')).hexdigest()[:12]
    return os.path.join(CACHE_DIR, h + '.pkl')


def _cache_load(cp, key):
    try:
        with open(cp, 'rb') as f:
            d = pickle.load(f)
        return d['rows'] if d.get('key') == key else None
    except Exception:
        return None


def _cache_store(cp, key, rows):
    try:
        os.makedirs(CACHE_DIR, exist_ok=True)
        tmp = '%s.%d.tmp' % (cp, os.getpid())
        with open(tmp, 'wb') as f:
            pickle.dump({'key': key, 'rows': rows}, f, protocol=5)
        os.replace(tmp, cp)
    except Exception:
        pass


def read_sheet(path, name, keep_names=None, cache=True):
    z = zipfile.ZipFile(path)
    try:
        raw = z.read(_sheet_target(z, name))
        shared_raw = z.read(_SHARED) if _SHARED in z.namelist() else None
    finally:
        z.close()
    key = _cache_key(raw, shared_raw, keep_names)
    cp = _cache_path(path, name, keep_names) if (cache and CACHE_ENABLED) else None
    rows = None
    if cp:
        rows = _cache_load(cp, key)
    if rows is None:
        rows = _parse_rows(raw, _shared_from_bytes(shared_raw), keep_names)
        if cp:
            _cache_store(cp, key, rows)
    return rows


def save_xlsx(path, replace, out_path=None, drop=()):
    """把 replace={zip内路径: bytes} 写回 xlsx, 其余条目原样复制; drop 里的条目丢弃。

    关键: 非 xml/rels 条目用 ZIP_STORED 直存 —— 账本里 146MB 全是已压缩的
    png 照片, 对它们做 deflate 只会白花 ~11s 换 ~6% 体积。xml/rels 仍压缩。
    drop 支持前缀写法(以 '/' 结尾表示整个目录)。
    """
    drop = tuple(drop)
    out_path = out_path or path
    tmp = out_path + '.tmp'
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(tmp, 'w') as dst:
        for it in src.infolist():
            if it.filename in drop or any(d.endswith('/') and it.filename.startswith(d) for d in drop):
                continue
            if it.filename in replace:
                data = replace[it.filename]
                ct = zipfile.ZIP_DEFLATED
            else:
                data = src.read(it.filename)
                ct = zipfile.ZIP_DEFLATED if it.filename.endswith(('.xml', '.rels')) else zipfile.ZIP_STORED
            zi = zipfile.ZipInfo(it.filename, date_time=it.date_time)
            zi.external_attr = it.external_attr
            zi.compress_type = ct
            dst.writestr(zi, data)
    os.replace(tmp, out_path)
    return out_path
