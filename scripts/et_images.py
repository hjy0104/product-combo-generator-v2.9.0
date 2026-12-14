# -*- coding: utf-8 -*-
"""从 WPS 价册里取「单元格内嵌图」的真原图字节

支持两种容器：

1) **WPS 原始件（.et 内核的 OLE 复合文档）**——真高清的唯一来源
   文件头 d0cf11e0a1b11ae1，内部三条流：
     · Workbook          BIFF8 工作簿数据
     · ETExtData         扩展数据
     · ETCellImageData   **一个 zip**，里面有：
           xl/cellImages.xml          <etc:cellImage><xdr:pic><xdr:cNvPr name="ID_xxx"> … r:embed="rIdN"
           xl/_rels/cellImages.xml.rels   rIdN -> media/imageN.png（也可能是外链 URL）
           xl/media/*                 真原图（实测 700~1200px，200~400KB/张）
   注意大小写是 `cellImages.xml`（大写 I），不是 OOXML 标准的 `cellimages.xml`。

2) **带图 xlsx**（非 kdocs 导出件）：xl/cellimages.xml + xl/media/*
   —— 普通 xlsx 走这条，逻辑同 extract_pool.parse_images_index。

kdocs「导出为 Excel」的产物两种都没有：xl/media 空、无 cellimages，图片字节根本没导出，
只能回在线文档逐格渲染（300% 封顶、100–260px）。这就是本模块存在的理由。
"""
import io
import re
import struct
import zipfile
from pathlib import Path

CFB_SIG = bytes.fromhex('d0cf11e0a1b11ae1')
MIME_EXT = {'image/png': 'png', 'image/jpeg': 'jpg', 'image/jpg': 'jpg',
            'image/gif': 'gif', 'image/webp': 'webp', 'image/bmp': 'bmp'}


# ---------------- CFB（OLE 复合文档）读取 ----------------
def is_cfb(path) -> bool:
    try:
        with open(path, 'rb') as f:
            return f.read(8) == CFB_SIG
    except OSError:
        return False


def _cfb_fat(d):
    hdr = d[:512]
    ssz = 1 << struct.unpack_from('<H', hdr, 0x1e)[0]
    n_fat = struct.unpack_from('<I', hdr, 0x2c)[0]
    difat_start = struct.unpack_from('<I', hdr, 0x44)[0]
    n_difat = struct.unpack_from('<I', hdr, 0x48)[0]
    difat = [struct.unpack_from('<I', hdr, 0x4c + 4 * i)[0] for i in range(109)]
    difat = [v for v in difat if v < 0xFFFFFFFA]
    cur = difat_start
    for _ in range(n_difat + 8):
        if cur >= 0xFFFFFFFA:
            break
        s = d[512 + cur * ssz:512 + (cur + 1) * ssz]
        vals = list(struct.unpack('<%dI' % (ssz // 4), s))
        difat += [v for v in vals[:-1] if v < 0xFFFFFFFA]
        cur = vals[-1]
    fat = []
    for fs in difat[:n_fat]:
        fat += list(struct.unpack('<%dI' % (ssz // 4), d[512 + fs * ssz:512 + (fs + 1) * ssz]))
    return ssz, fat


def cfb_streams(path):
    """→ {流名: bytes}（只含大流；小流在 mini stream 里，这里用不到）"""
    d = Path(path).read_bytes()
    ssz, fat = _cfb_fat(d)
    dir_start = struct.unpack_from('<I', d, 0x30)[0]

    def chain(start):
        out, cur, seen = [], start, set()
        while cur < 0xFFFFFFFA and cur not in seen:
            seen.add(cur)
            out.append(cur)
            cur = fat[cur] if cur < len(fat) else 0xFFFFFFFE
        return out

    out, dirsec = {}, dir_start
    entries = []
    while dirsec < 0xFFFFFFFA:
        s = d[512 + dirsec * ssz:512 + (dirsec + 1) * ssz]
        for k in range(ssz // 128):
            e = s[k * 128:(k + 1) * 128]
            nlen = struct.unpack_from('<H', e, 64)[0]
            if nlen < 2:
                continue
            name = e[:nlen - 2].decode('utf-16-le', errors='ignore')
            entries.append((name, e[66], struct.unpack_from('<I', e, 116)[0],
                            struct.unpack_from('<Q', e, 120)[0]))
        dirsec = fat[dirsec] if dirsec < len(fat) else 0xFFFFFFFE
    for name, typ, start, size in entries:
        if typ != 2 or size <= 0:   # 2 = 流
            continue
        buf = bytearray()
        for s in chain(start):
            buf += d[512 + s * ssz:512 + (s + 1) * ssz]
            if len(buf) >= size:
                break
        out[name] = bytes(buf[:size])
    return out


# ---------------- 图片索引 ----------------
def _rels(z, member):
    txt = z.read(member).decode('utf-8', 'ignore')
    out = {}
    for m in re.finditer(r'<Relationship[^>]*>', txt):
        tag = m.group(0)
        rid = re.search(r'Id="([^"]+)"', tag)
        tgt = re.search(r'Target="([^"]+)"', tag)
        if rid and tgt:
            out[rid.group(1)] = tgt.group(1)
    return out


def _find(z, names, want):
    for n in names:
        if n.lower() == want.lower():
            return n
    return None


def _norm_target(t, base='xl/'):
    if re.match(r'^[a-zA-Z]+://', t):
        return None                     # 外链（kdocs 附件），zip 里没有字节
    t = t.replace('\\', '/')
    while t.startswith('../'):
        t = t[3:]
    return t if t.startswith('xl/') else base + t.lstrip('/')


def image_zip(path):
    """→ (ZipFile, 描述)。.et 取 ETCellImageData 流；zip 类文件直接用它自己。"""
    p = Path(path)
    if is_cfb(p):
        streams = cfb_streams(p)
        blob = streams.get('ETCellImageData') or streams.get('ETCellImagesData')
        if not blob:
            raise ValueError('OLE 里没有 ETCellImageData 流（不是 WPS 表格原件？）')
        if blob[:4] != b'PK\x03\x04':
            raise ValueError('ETCellImageData 不是 zip')
        return zipfile.ZipFile(io.BytesIO(blob)), 'ETCellImageData'
    return zipfile.ZipFile(p), 'xlsx'


def pic_map(path):
    """→ ({ID: zip内路径}, {ID: 外链URL})"""
    z, _kind = image_zip(path)
    names = z.namelist()
    ci = _find(z, names, 'xl/cellImages.xml')
    if not ci:
        return {}, {}
    rels_member = _find(z, names, 'xl/_rels/cellImages.xml.rels')
    rels = _rels(z, rels_member) if rels_member else {}
    xml = z.read(ci).decode('utf-8', 'ignore')
    local, ext = {}, {}
    for pic in re.finditer(r'<xdr:pic>.*?</xdr:pic>', xml, re.S):
        blk = pic.group(0)
        nm = re.search(r'<xdr:cNvPr[^>]*name="([^"]+)"', blk)
        em = re.search(r'r:embed="([^"]+)"', blk)
        lm = re.search(r'r:link="([^"]+)"', blk)
        rid_m = em or lm          # r:link = 附件引用（token 形式），zip 里没有字节
        if not nm or not rid_m:
            continue
        iid = nm.group(1)
        tgt = rels.get(rid_m.group(1), '')
        path_in_zip = _norm_target(tgt) if tgt else None
        if path_in_zip and path_in_zip in names:
            local[iid] = path_in_zip
        elif tgt:
            ext[iid] = tgt
    return local, ext


def extract(path, outdir, only=None, verbose=True):
    """把每个 ID 的原图写到 outdir/<ID>.<ext>

    → dict(ok, media, ext_refs, skipped, sizes)
    only: 只取这些 ID（None = 全取）
    """
    outdir = Path(outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    local, ext = pic_map(path)
    want = (set(only) if only else None)
    z, kind = image_zip(path)
    stats = {'ok': 0, 'bytes': 0, 'ext_refs': [], 'missing': [], 'kind': kind,
             'total': len(local)}
    dims = []
    for iid, member in local.items():
        if want is not None and iid not in want:
            continue
        try:
            data = z.read(member)
        except (KeyError, zipfile.BadZipFile):
            stats['missing'].append(iid)
            continue
        e = Path(member).suffix.lstrip('.').lower()
        if e == 'jpeg':
            e = 'jpg'
        fp = outdir / f'{iid}.{e}'
        if fp.exists() and fp.stat().st_size == len(data):
            stats['ok'] += 1
            stats['bytes'] += len(data)
            continue
        fp.write_bytes(data)
        stats['ok'] += 1
        stats['bytes'] += len(data)
        if len(dims) < 8:
            try:
                from PIL import Image
                im = Image.open(io.BytesIO(data))
                dims.append(f'{im.size[0]}×{im.size[1]}')
            except Exception:
                pass
    for iid in (want or set(ext)):
        if iid in ext and (want is None or iid in want):
            stats['ext_refs'].append((iid, ext[iid]))
    stats['dims'] = dims
    if verbose:
        print(f'  [{kind}] cellImages 条目 {len(local) + len(ext)}：可解出原图 {len(local)}，'
              f'外链引用（zip 里没有字节）{len(ext)}')
        if stats['ok']:
            print(f'  已导出 {stats["ok"]} 张，共 {stats["bytes"] / 1e6:.1f} MB'
                  + (f'；抽样像素 {", ".join(dims)}' if dims else ''))
    return stats


if __name__ == '__main__':
    import argparse
    import sys
    ap = argparse.ArgumentParser(description='从 WPS 原件/xlsx 导出单元格原图')
    ap.add_argument('--src', required=True)
    ap.add_argument('--out', required=True)
    ap.add_argument('--only', default='', help='只要这些 ID（逗号分隔）')
    a = ap.parse_args()
    only = [x.strip() for x in a.only.split(',') if x.strip()] or None
    st = extract(a.src, a.out, only)
    if st['ext_refs']:
        print(f'  外链 {len(st["ext_refs"])} 个（这些图不在原件里，得回在线文档或走附件接口）')
    sys.exit(0 if st['ok'] else 1)
