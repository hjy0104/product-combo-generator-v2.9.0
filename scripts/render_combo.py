# -*- coding: utf-8 -*-
"""组合结果 → xlsx（交付表严格照用户指定模板「返回模板.xlsx」+ WPS 内嵌图 + Excel 兼容版）

用法：
    python render_combo.py --pool build/products.jsonl --combos build/combos.json \
        --images build/images_index.json --sources build/sources.json \
        --rules rules.json --out build/output/方案.xlsx [--qc-report build/qc.json]

交付模板（用户 2026-11-24 指定 `assets/返回模板.xlsx`，优先级最高，不许自行发挥）：
    第 1 行  表头 A:W 价册属性 23 列 + 最右侧 2 列合计（按 price.field：价格列 + 市场价），微软雅黑 12 加粗、绿底 #92D050
    第 2 行起 数据区，一个「档位」一张工作表；表内按方案分块：
             序号（A）纵向合并、合计 2 列（价格列 + 市场价）纵向合并且黄底 = ROUND(SUM(...),2)
    没有合并标题行 —— 模板第 1 行就是表头，别自己加一行把表头挤到第 2 行。

工作表：
    1..n  {档位}档      本文件定义的模板表，一个档位一张表，表内每块一个方案
    n+1   组合方案总表  方案编号/场景/构成/件数/代发合计/市场价合计/倍率/建议报价/毛利率/卖点
    n+2   规则与校验    场景结构、规则摘要、枚举统计、质检结论

字号约定：表头与正文统一 微软雅黑 12（跟模板）；只有「规则与校验」页大标题 16。
"""
import argparse
import hashlib
import io
import json
import re
import sys
import zipfile
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ---------------- 交付模板（用户 2026-11-24 指定 `assets/返回模板.xlsx`，优先级最高） ----------------
# 表头 = 模板第 1 行，逐字逐序，不许增删改（含「京东/顺丰代发价」这个写法、合计表头的换行）
TPL = ['序号', '品牌', '品名', '内配', '规格', '条形码', '箱规', '保质期',
       '集采价', '代发价', '京东/顺丰代发价', '市场价', '产品图片', '链接', '备注',
       '产地', '大类', '税收编码', '税率', '产品尺寸', '发货地', '快递', '偏远不发货地区']
# 最右侧合计列（2026-12-06 用户口径：按方案价格字段 price.field 只保留 2 列）：
#   代发价           → 合计代发价 + 合计市场价
#   集采价           → 合计集采价 + 合计市场价
#   京东/顺丰代发价  → 合计京顺代发价 + 合计市场价
# 一个方案（一个纵向块）一组，纵向合并且黄底，值 = ROUND(SUM(块内该列),2)。
# 注意：市场价恒保留；价格列由 price.field 决定，不再把三种价格全堆在最右侧。
SUM_MAP = {
    '集采价':          ('合计\n集采价', 13),
    '代发价':          ('合计\n代发价', 9),
    '京东/顺丰代发价': ('合计\n京顺\n代发价', 13),
    '市场价':          ('合计\n市场价', 13),
}
# 规则里可能出现的同义写法，统一映射到 TPL 里的价册列名
FIELD_ALIAS = {
    '京顺代发价': '京东/顺丰代发价',
    '京东顺丰代发价': '京东/顺丰代发价',
    '京东/顺丰': '京东/顺丰代发价',
    '顺丰代发价': '京东/顺丰代发价',
}
# 列宽（2026-12-01）：逐列照抄用户模板 assets/返回模板.xlsx 的真实列宽，不许自行放大。
# 模板：A 9.14 / C 20.64 / D 9.14 / I 9.14 / M 20.64 / N 9.14 / Y 9，其余 13
W_BASE = [9.14, 13, 20.64, 9.14, 13, 13, 13, 13, 9.14, 13, 13, 13, 20.64, 9.14, 13, 13, 13, 13, 13,
          13, 13, 13, 13]


def configure_sum(field):
    """按方案价格字段切换最右侧合计列，返回 (源列列表, 表头列表)。

    渲染 main 与质检 main 都必须在读到 rules 后调用一次，两边口径才一致。
    未识别的价格字段回落到「代发价」，并在说明页如实写出实际使用的口径。
    """
    global SUM_COLS, SUM_SRC, COLS, WIDTHS
    key = str(field or '').strip()
    key = FIELD_ALIAS.get(key, key)
    if key not in SUM_MAP:
        key = '代发价'
    pair = [key, '市场价']
    SUM_SRC = pair
    SUM_COLS = [SUM_MAP[k][0] for k in pair]
    COLS = TPL + SUM_COLS
    WIDTHS = W_BASE + [SUM_MAP[k][1] for k in pair]
    return pair


configure_sum('代发价')   # 模块默认值；main 会按本次 rules.price.field 重设

IMG_COL = get_column_letter(TPL.index('产品图片') + 1)   # M
LINK_COL = get_column_letter(TPL.index('链接') + 1)      # N
HEADER_ROW = 1      # 模板第 1 行就是表头（没有合并标题行）
DATA_START = 2

FONT = '微软雅黑'                          # 模板字体
SZ_HEAD, SZ_BODY = 12, 12
SZ_TITLE = 16                              # 只有「规则与校验」页大标题用
IMG_BOX = (128, 96)      # 图片显示框（像素），等比缩放、不拉伸；高度按模板行高 80 磅（≈107px）留余量
ROW_H = 80               # 数据行行高（磅），与模板一致（2026-12-01 由 122 改为 80）
ROW_H_MIN = 80           # 模板数据行高（无图时按此起，文字多再往上加）
ROW_MODE = 'template'    # 行高口径：template=统一 ROW_H（照模板，2026-12-01 固定口径 18）；auto=按文字折行加高
ZOOM = 50                # 所有工作表页面缩放固定 50%（用户 2026-12-01 由 40% 调整为 50%）


def _dlen(txt):
    """显示宽度：中文/全角算 2，ASCII 算 1（与 src/qc/check_xlsx.py 同口径）"""
    return sum(2 if ord(c) > 0x2E80 else 1 for c in str(txt))


def _row_need(ws, row, ncol):
    """该行文字需要的行数：按各列实际列宽折行，取最大（长内配/长备注不会被截断）"""
    need = 1
    for j in range(1, ncol + 1):
        v = ws.cell(row=row, column=j).value
        if v is None or str(v).strip() == '':
            continue
        w = ws.column_dimensions[get_column_letter(j)].width or 8.43
        usable = max(4.0, w - 1.0)
        ln = sum(max(1, int(-(-_dlen(seg) // usable))) for seg in str(v).split('\n'))
        need = max(need, ln)
    return need

SUM_H = ['方案编号', '场景', '方案名称', '构成', '件数', '代发合计', '市场价合计', '倍率',
         '建议报价', '毛利率', '卖点与报价依据']
SUM_W = [9, 18, 26, 58, 6, 15, 15, 8, 10, 9, 58]

HEAD_FILL = PatternFill('solid', fgColor='FF92D050')     # 表头绿底（同模板）
SUM_FILL = PatternFill('solid', fgColor='FFFFFF00')      # 合计列黄底（同模板）
HL_FILL = PatternFill('solid', fgColor='FF92D050')       # 备注「独家定制」高亮
ZEBRA = PatternFill('solid', fgColor='FFF7F7F7')         # 总表隔行
THIN = Side(style='thin')                                 # 模板是默认细边框
MED = Side(style='medium')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
TF = Font(name=FONT, size=SZ_TITLE, bold=True, color='FF000000')
HF = Font(name=FONT, size=SZ_HEAD, bold=True, color='FF000000')
BF = Font(name=FONT, size=SZ_BODY, color='FF000000')
LINK_F = Font(name=FONT, size=SZ_BODY, color='FF0000FF', underline='single')
CEN = Alignment(horizontal='center', vertical='center', wrap_text=True)
LEFT = Alignment(horizontal='left', vertical='center', wrap_text=True)


# ---------------- 图片 ----------------
def img_px(data):
    """只读文件头取像素尺寸，不依赖 Pillow。识别不了返回 None。"""
    try:
        if data[:8] == b'\x89PNG\r\n\x1a\n':
            return int.from_bytes(data[16:20], 'big'), int.from_bytes(data[20:24], 'big')
        if data[:2] == b'\xff\xd8':                       # JPEG
            i, n = 2, len(data)
            while i + 9 < n:
                if data[i] != 0xFF:
                    i += 1
                    continue
                m = data[i + 1]
                if 0xC0 <= m <= 0xCF and m not in (0xC4, 0xC8, 0xCC):
                    return (int.from_bytes(data[i + 7:i + 9], 'big'),
                            int.from_bytes(data[i + 5:i + 7], 'big'))
                if m in (0xD8, 0xD9) or m == 0x01 or 0xD0 <= m <= 0xD7:
                    i += 2
                    continue
                i += 2 + int.from_bytes(data[i + 2:i + 4], 'big')
        if data[:6] in (b'GIF87a', b'GIF89a'):
            return (int.from_bytes(data[6:8], 'little'), int.from_bytes(data[8:10], 'little'))
        if data[:2] == b'BM':
            return (int.from_bytes(data[18:22], 'little'), int.from_bytes(data[22:26], 'little'))
    except (IndexError, ValueError):
        pass
    return None


def fit_box(px, box=IMG_BOX):
    """等比缩放到显示框内（小图放大、大图缩小），返回显示宽高（像素）。"""
    if not px:
        return box
    w, h = px
    if w <= 0 or h <= 0:
        return box
    s = min(box[0] / w, box[1] / h)
    return max(1, int(round(w * s))), max(1, int(round(h * s)))


def find_local_pic(iid, pics_dirs):
    """在本地图片目录里找 <DISPIMG_ID>.<ext>（kdocs 在线单元格导图的落盘命名）"""
    if not iid:
        return None
    for d in pics_dirs:
        for ext in ('png', 'jpg', 'jpeg', 'webp'):
            p = Path(d) / f'{iid}.{ext}'
            if p.exists() and p.stat().st_size > 800:
                return p
    return None


def extract_images(pids, recs, img_idx, sources, pics_dirs=None):
    """图片取字节，按清晰度优先级：

    通道 0/B（最优先）源册 media：images_index.json 里的 "A|ID_xxx" -> xl/media/imageN.png
        源册若是 kdocs 里的原始件（几百 MB 那种），media 里就是**原图字节**，最清晰。
        只要源册带图片实体，就优先用它——比在线导图的缩略图清得多。
    通道 A（其次）本地图，按目录顺序找：<pics>/<DISPIMG_ID>.png
        build/pics_origin（原件抽出的真原图，700–1200px）> build/pics_clean（在线导图裁边）> build/pics
        kdocs 「导出为 Excel」的件不含任何图片实体（xl/media 空、cellimages 空），
        这时只能用 grab_cellpics.js 把单元格 ToImageDataURL 导成图，这里按 ID 命中。
        注意上限：在线渲染 300% 封顶、匿名源图 100–260px，见 SKILL.md「产品图片」。
    """
    pics_dirs = [Path(d) for d in (pics_dirs or []) if str(d)]
    out, zfs = {}, {}
    stat = {'local': 0, 'media': 0, 'miss': 0, 'mismatch': 0}
    for pid in pids:
        r = recs[pid]
        src = str(r['_src'])[:1]
        iid = str(r.get('产品图片') or '').strip()

        media = img_idx.get(f"{src}|{iid}") if iid else None
        if media:
            # 2026-12-12 健壮性：旧 images_index 的 media 编号可能对不上重导后的新快照
            # （如 image934.png 在新册已不存在），此时 read 抛 KeyError。不能直接崩，
            # 降级到本地原图通道——本地 pics_origin 有同一张原图，取图不缺且更稳。
            try:
                if src not in zfs:
                    zfs[src] = zipfile.ZipFile(sources[src])
                data = zfs[src].read(media)
            except KeyError:
                print(f'  [warn] {pid} 源册 media 缺 {media}（索引与快照错位），回退本地原图')
                media = None
                stat['mismatch'] += 1
            else:
                # 2026-12-12 根治「静默错图」：快照重导后 media 编号可能仍在、但内容已换成
                # 另一款产品（如北大荒大米指向沃隆坚果礼盒）——不抛错、旧 QC 自证循环也抓不到。
                # 本地 pics_origin/<产品图片ID> 按 ID 命名、与快照重导无关，是该产品的真图。
                # 用真图 SHA1 交叉校验 media 图；不一致即判索引错位，回退本地真图，绝不贴错图。
                local_fp = find_local_pic(iid, pics_dirs)
                if local_fp:
                    lsha = hashlib.sha1(local_fp.read_bytes()).hexdigest()
                    msha = hashlib.sha1(data).hexdigest()
                    if lsha != msha:
                        print(f'  [warn] {pid} 源册 media {media} 内容与该产品原图不符（索引错位/静默错图），回退本地原图')
                        media = None
                        stat['mismatch'] += 1
        if media:
            sha1 = hashlib.sha1(data).hexdigest()
            ext = Path(media).suffix.lstrip('.').lower() or 'png'
            out[pid] = {'id': 'ID_' + sha1[:32].upper(), 'ext': ext, 'data': data,
                        'sha1': sha1, 'px': fit_box(img_px(data))}
            stat['media'] += 1
            continue

        fp = find_local_pic(iid, pics_dirs)
        if fp:
            data = fp.read_bytes()
            sha1 = hashlib.sha1(data).hexdigest()
            out[pid] = {'id': 'ID_' + sha1[:32].upper(), 'ext': fp.suffix.lstrip('.').lower() or 'png',
                        'data': data, 'sha1': sha1, 'px': fit_box(img_px(data))}
            stat['local'] += 1
            continue

        print(f'  [warn] {pid} 无图（{r["品牌"]} {r["品名"]}）：源册没有图片实体，本地导图目录也没有 '
              f'{iid or "(空ID)"}.png。先跑 python scripts/fetch_pics.py --work build')
        stat['miss'] += 1
    zfs.clear()
    print(f'  图片通道：源册 media（原图）{stat["media"]} / 本地导图 {stat["local"]} / 缺图 {stat["miss"]}'
          f' / 索引错位回退 {stat["mismatch"]}' if stat['mismatch'] else
          f'  图片通道：源册 media（原图）{stat["media"]} / 本地导图 {stat["local"]} / 缺图 {stat["miss"]}')
    return out


ET = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'


def build_cellimages(images):
    """一个图片 ID 一条 cellImage；xfrm 的 cx/cy 用等比缩放后的显示尺寸，保证清晰不变形。"""
    uniq = {}
    for im in images.values():
        uniq[im['id']] = (im['ext'], im['data'], im['px'])
    media, rels, pics = {}, [], []
    for i, (disp, (ext, data, px)) in enumerate(sorted(uniq.items()), 1):
        name = f'image{i}.{ext}'
        media[name] = data
        rid = f'rId{i}'
        rels.append(f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/{name}"/>')
        cx, cy = px[0] * 9525, px[1] * 9525
        pics.append(f'<etc:cellImage><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{i}" name="{disp}"/>'
                    f'<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>'
                    f'<xdr:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
                    f'<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
                    f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic></etc:cellImage>')
    ci = (ET + '<etc:cellImages xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
          'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
          'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
          'xmlns:etc="http://www.wps.cn/officeDocument/2017/etCustomData">'
          + ''.join(pics) + '</etc:cellImages>')
    rl = (ET + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
          + ''.join(rels) + '</Relationships>')
    return ci, rl, media


def inject(src_path, dst_path, images):
    ci, crl, media = build_cellimages(images)
    zin = zipfile.ZipFile(src_path)
    entries = {n: zin.read(n) for n in zin.namelist()}
    zin.close()

    ct = entries['[Content_Types].xml'].decode('utf-8')
    add = ''
    for ext in {Path(m).suffix.lstrip('.').lower() for m in media}:
        if f'Extension="{ext}"' not in ct:
            mime = 'image/png' if ext == 'png' else ('image/jpeg' if ext in ('jpeg', 'jpg') else 'application/octet-stream')
            add += f'<Default Extension="{ext}" ContentType="{mime}"/>'
    if 'cellimages.xml' not in ct:
        add += '<Override PartName="/xl/cellimages.xml" ContentType="application/vnd.wps-officedocument.cellimage+xml"/>'
    entries['[Content_Types].xml'] = ct.replace('</Types>', add + '</Types>').encode('utf-8')

    wr = entries['xl/_rels/workbook.xml.rels'].decode('utf-8')
    ids = re.findall(r'Id="rId(\d+)"', wr)
    nrid = f'rId{max(int(x) for x in ids) + 1}' if ids else 'rId100'
    wr = wr.replace('</Relationships>',
                    f'<Relationship Id="{nrid}" Type="http://www.wps.cn/officeDocument/2020/cellImage" Target="cellimages.xml"/></Relationships>')
    entries['xl/_rels/workbook.xml.rels'] = wr.encode('utf-8')
    entries['xl/cellimages.xml'] = ci.encode('utf-8')
    entries['xl/_rels/cellimages.xml.rels'] = crl.encode('utf-8')
    for name, data in media.items():
        entries[f'xl/media/{name}'] = data

    def repl(mo):
        op, fid = mo.group(1), mo.group(2)
        if 't="str"' not in op:
            op = op[:-1] + ' t="str">'
        return f'{op}<f>_xlfn.DISPIMG("{fid}",1)</f><v>=DISPIMG("{fid}",1)</v></c>'

    for name in [n for n in entries if re.match(r'xl/worksheets/sheet\d+\.xml$', n)]:
        xml = entries[name].decode('utf-8')
        xml2 = re.sub(r'(<c r="' + IMG_COL + r'\d+"[^>]*>)<f[^>]*>_xlfn\.DISPIMG\("([^"]+)",1\)</f>(?:<v\s*/>|<v></v>)?</c>',
                      repl, xml)
        if xml2 != xml:
            entries[name] = xml2.encode('utf-8')

    with zipfile.ZipFile(dst_path, 'w', zipfile.ZIP_DEFLATED) as z:
        for n, data in entries.items():
            z.writestr(n, data)


# ---------------- 文案 ----------------
def short_name(name, brand):
    nm = str(name)
    if brand and nm.startswith(brand):
        nm = nm[len(brand):].strip()
    nm = re.sub(r'[（(].*?[)）]', '', nm)
    # 2026-11-16 修复：品名常以规格开头（"4.0g 新西兰进口全脂纯牛奶250ml*12礼盒"），
    # 原来取第一个空格片段会把名字吃成空串。改为取"去掉数字后最长"的片段。
    _segs = [x for x in re.split(r'[\s/，,]+', nm) if x.strip()]
    if _segs:
        nm = max(_segs, key=lambda x: (len(re.sub(r'[\d.]+', '', x)), len(x)))
    nm = re.sub(r'\d+(?:\.\d+)?\s*(?:ml|g|kg|l|升|斤)', '', nm, flags=re.I)
    nm = re.sub(r'[*x×+]\s*\d+(?:\.\d+)?\s*(?:ml|g|kg|l)?', '', nm, flags=re.I)
    _before_strip = nm
    for _ in range(3):
        nm = re.sub(r'[-—+]?(礼盒装?|礼袋|桶装|罐装|盒装|瓶装|实惠装|超值装|优享装|轻量装|经典装|特级装|桶|袋|提)$', '', nm)
    # 2026-11-25 修复：剥完品类词只剩「大」（如「旺旺大礼盒」→「大」）时保留剥之前的样子，
    # 否则总表「构成」列会写成「旺旺 大」这种半截名字
    if len(nm) < 2:
        nm = _before_strip
    # 2026-11-25 修复：规格去掉后常留一个悬空的「+盒」「瓶」（「坚果福礼1.05kg+960ml盒」
    # 「望山楂礼盒300mL*8瓶」），一并清掉；留下 ≥3 字才剥，避免把名字剥空
    _tmp = re.sub(r'[+×x*]?\s*(?:盒|箱|瓶|罐|袋|桶|提|包)$', '', nm)
    if len(_tmp) >= 3:
        nm = _tmp
    nm = re.sub(r'\d+(?:\.\d+)?$', '', nm).strip()
    nm = re.sub(r'^[/·*·\-—+]+|[/·*·\-—+]+$', '', nm).strip()
    return nm[:14]


def sell_point(cb, quote_ratio, field='代发价'):
    seg = []
    for x in cb['items']:
        tag = x['role']
        nm = short_name(x['name'], x['brand'])
        seg.append(f"{x['brand']}{nm}" if nm else f"{x['brand']}{tag}")
    tier_s = sum(1 for x in cb['items'] if x.get('tier') == 'S')
    # 成本口径跟随 rules.price.field（集采/代发/京顺），别写死「代发」——
    # 本单口径是集采价，写「代发 901.90」会让客户以为代发价只要 901 元
    cost_label = str(field or '代发价').replace('价', '')
    # 报价可能是成本加成（quote_fixed）而非市场价×比例，这里按实际比值显示，
    # 否则会出现「市场价合计 465 元，按 60% 报价 345 元」这种自相矛盾的句子
    real_ratio = (cb['quote'] / cb['sum_m']) if cb.get('sum_m') else quote_ratio
    tail = f"市场价合计 {cb['sum_m']:.0f} 元，按 {real_ratio:.0%} 报价 {cb['quote']} 元；" \
           f"{cost_label} {cb['sum_k']:.2f} 元，毛利率 {cb['margin']:.0%}"
    if tier_s >= len(cb['items']) - 1:
        tail += '；S 级大牌为主，收礼人一眼认牌'
    elif tier_s:
        tail += f'；含 {tier_s} 款 S 级品牌'
    return ' + '.join(seg) + '；' + tail


# ---------------- 建表 ----------------
def _sheet_safe(name):
    """工作表名：去掉 Excel 禁用字符，截断 31 字（WPS/Excel 同名也会报错）"""
    nm = re.sub(r'[\[\]:*?/\\]', '', str(name or '')).strip() or '方案'
    return nm[:31]


def tier_of(cb):
    """档位标签：combos 里写 tier（档位价）优先，其次 quote（建议报价）"""
    t = cb.get('tier')
    if t in (None, ''):
        t = cb.get('quote')
    if isinstance(t, (int, float)):
        return f'{t:g}'
    return str(t or '').strip()


def _pf_tail(f):
    """固定套披露后缀（2026-12-09 预算跟随 / 2026-12-10 并入档位表解耦）：

    - follow 模式（pf.enabled=True）：跟随档位 X，已并入对应档位表 + 原配置价 X~Y；
    - legacy + 并入（enabled=False, merge=True）：并入 X 档工作表（预算仍按原配置价
      A~B 元，不跟随档位）——绝不谎称预算跟随；
    - legacy + 独立档（merge=False）：不显示（保持旧行为，独立「固定套」档）。
    """
    t = str(f.get('tier') or '')
    pf = f.get('price_follow') or {}
    jp = pf.get('json_price') or []
    price_txt = ('原配置价 %s~%s 元' % (jp[0], jp[1])) if len(jp) == 2 else ''
    if pf.get('inherit_global') and not price_txt and not pf.get('enabled'):
        # 2026-12-13：F01-F03 已删独立 price，legacy 时如实写继承全局；
        # follow 模式下预算就是档位区间，不再补任何「原配置价」字样。
        price_txt = '继承本次任务全局预算'
    # 2026-12-12 实测驱动动态件数披露（仅 count_mode=dynamic 的套；F/B 系列零回归）：
    # 写明本档最终采用几件、是否由 3→4 扩件、以及原因（实测 0 套才扩），与 meta 同源。
    dyn_txt = ''
    if pf.get('count_mode') == 'dynamic':
        ac = [int(x) for x in (pf.get('actual_counts') or [])]
        n_used = sum(ac)
        exp = pf.get('expanded') or {}
        if exp:
            dyn_txt = ('；动态件数 %s→%s 件（%s）'
                       % (exp.get('from') or '3', exp.get('to') or n_used,
                          exp.get('reason') or '基础件实测0套，扩件后出套'))
        elif n_used:
            plan = pf.get('expand_plan') or {}
            dyn_txt = ('；动态件数 采用基础%s件（未扩；%s）'
                       % (n_used, (plan.get('reason') or '基础件实测出套').split('；')[0]))
        else:
            plan = pf.get('expand_plan') or {}
            reason = f.get('reason') or ''
            dyn_txt = ('；动态件数 本档未出套（%s）'
                       % (reason or plan.get('reason') or '基础件实测0套'))
    if pf.get('enabled'):
        parts = []
        if t and t != '固定套':
            parts.append('跟随档位 %s，已并入对应档位表' % t)
        if price_txt:
            parts.append(price_txt)
        if dyn_txt:
            parts.append(dyn_txt.lstrip('；'))
        return ('（%s）' % '；'.join(parts)) if parts else ''
    # legacy：预算不跟随档位
    if pf.get('merge') and t and t != '固定套':
        # 并入 X 档工作表（预算仍按原配置价 A~B 元，不跟随档位）——不谎称跟随。
        # 用顿号而非嵌套括号，避免与 _pf_tail 外层括号叠成「（…（…））」。
        inner = '并入 %s 档工作表' % t
        if pf.get('inherit_global'):
            inner += '，预算继承本次任务全局预算，不跟随档位'
        else:
            inner += '，预算仍按%s，不跟随档位' % (price_txt if price_txt else '原配置价')
        if dyn_txt:
            inner += dyn_txt
        return '（%s）' % inner
    return ('（%s）' % dyn_txt.lstrip('；')) if dyn_txt else ''


def _budget_word(f):
    """固定套预算披露用词（2026-12-13）：跟随任务档位时不再写「该套预算」，
    避免被读成固定套自带独立预算；legacy 回退仍如实标注原配置价。"""
    pf = f.get('price_follow') or {}
    return ('本档预算（跟随本次任务档位）' if pf.get('enabled')
            else '该套预算（原配置价）')


def group_by_tier(combos, single=False):
    """[(工作表名, [该档的方案...])]：默认一个档位一张表，single=True 时全部并到一张「方案明细」。

    顺序按档位首次出现的先后，不重排——方案编号里的档位顺序就是用户心里的顺序。
    single 由 rules.other.single_detail_sheet 开启（用户 2026-12-02：三档放同一张 sheet）。
    """
    if single:
        return [('方案明细', list(combos))]
    order, bucket = [], {}
    for cb in combos:
        t = tier_of(cb) or '方案'
        if t not in bucket:
            bucket[t] = []
            order.append(t)
        bucket[t].append(cb)
    out, used = [], set()
    for t in order:
        # 「档」由渲染统一补：tier 规范写法是不带「档」的档位价/方案名（如「100元」「元旦礼包」）。
        # 防御：规则若误写成「100元档」，不再拼出「100元档档」（2026-12-07）。
        label = t if t.endswith('档') else f'{t}档'
        nm = _sheet_safe(label)
        k = 2
        while nm in used:
            nm = _sheet_safe(f'{label}({k})')
            k += 1
        used.add(nm)
        out.append((nm, bucket[t]))
    return out


def build_sum_sheet(wb, combos, quote_ratio, field='代发价'):
    """组合方案总表：一眼看到每套的档位/场景/构成/成本/倍率/报价/毛利，与明细表的序号对应"""
    ws = wb.create_sheet('组合方案总表')
    ws.sheet_view.zoomScale = ZOOM
    h1 = list(SUM_H)
    h1[5] = f'{field}合计'
    for j, h in enumerate(h1, 1):
        c = ws.cell(row=1, column=j, value=h)
        c.font, c.fill, c.border, c.alignment = HF, HEAD_FILL, BORDER, CEN
    ws.row_dimensions[1].height = 34
    for j, w in enumerate(SUM_W, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = 'D2'

    for i, cb in enumerate(combos, 2):
        scn = cb.get('scenario') or '综合'
        vals = [cb['no'], scn,
                ' + '.join(dict.fromkeys(x['role'] for x in cb['items']))
                # 序号为个位数时 str(no)[1:] 为空，会拼出一个悬空的「·」（2026-11-19 实测）
                + (f"·{str(cb['no'])[1:]}" if len(str(cb.get('no') or '')) > 1
                   and str(cb.get('no') or '')[:1].isdigit() else ''),
                ' + '.join(
                    f"{x['brand']} {short_name(x['name'], x['brand'])}（{x['k']:.0f}）" for x in cb['items']),
                len(cb['items']), cb['sum_k'], cb['sum_m'], cb['ratio'],
                cb['quote'], cb['margin'], sell_point(cb, quote_ratio, field)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row=i, column=j, value=v)
            c.font = BF
            c.border = BORDER
            c.alignment = LEFT if j in (3, 4, 11) else CEN
            if i % 2 == 0:
                c.fill = ZEBRA
        ws.cell(row=i, column=6).number_format = '#,##0.00'
        ws.cell(row=i, column=7).number_format = '#,##0'
        ws.cell(row=i, column=8).number_format = '0.00"×"'
        ws.cell(row=i, column=9).number_format = '#,##0'
        ws.cell(row=i, column=10).number_format = '0%'
        ws.cell(row=i, column=1).font = Font(name=FONT, size=SZ_BODY, bold=True)
        # 行高按「构成」「卖点」两列的实际折行数算：16 件方案的构成串 280+ 字，
        # 固定 82 磅只能显示 5 行，末尾品类会被截掉（2026-11-18 实测）
        def _lines(txt, per):
            n = 0
            for seg in str(txt or '').split('\n'):
                n += max(1, -(-len(seg) // per))
            return n
        need = max(_lines(vals[3], 28), _lines(vals[10], 28), 1)
        ws.row_dimensions[i].height = max(82, 15 * need + 16)
    ws.auto_filter.ref = f'A1:K{len(combos) + 1}'


def _detail_head(ws):
    """第 1 行表头：A:W 价册属性 23 列 + 按价格字段的 2 列合计（模板第 1 行就是表头，没有合并标题行）"""
    for j, h in enumerate(COLS, 1):
        c = ws.cell(row=HEADER_ROW, column=j, value=h)
        c.font = HF
        c.fill = HEAD_FILL
        c.border, c.alignment = BORDER, CEN
    ws.row_dimensions[HEADER_ROW].height = 49.5   # 模板表头行高
    for j, w in enumerate(WIDTHS, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = f'A{DATA_START}'      # 模板就是冻结表头（A2）


def _tax_rate(v):
    """税率归一成 0.13（价册里可能写 0.13 / '13%' / '13'），判不出就把原文照放"""
    if v in (None, '', 'nan'):
        return None
    s = str(v).strip()
    if s.endswith('%'):
        s = s[:-1]
    try:
        f = float(s)
    except ValueError:
        return str(v)
    return f / 100 if f > 1 else f


# 本次进程内累积的「记录丢字段」台账：{pid: [字段]}，供调用方在出表后硬检查
# （2026-12-10 新增，起因见 audit_missing_fields 说明）
_REC_MISSING = {}


def _base_keys(recs, pids):
    """本批记录的「应有字段」基准：出现率 ≥50% 的 key。

    用途：判断某行缺某字段到底是「价册原表为空」还是「记录装配时把字段丢了」。
    只有大家都有的字段，个别行没有，才说明丢字段；整批都没有的字段（模板留有但该单不用）
    不报警，避免误伤。
    """
    from collections import Counter
    c = Counter()
    for p in pids:
        c.update(recs[p].keys())
    n = max(len(pids), 1)
    return {k for k, v in c.items() if v >= max(2, n * 0.5)}


def audit_missing_fields(recs, pids=None):
    """交付前硬检查：返回 {pid: [缺失的价册字段]}，只报「该有却没有」的 key。

    2026-12-10 新增。起因：从目录/恢复清单补捞进来的记录只带部分字段，渲染时 `r.get(h)`
    返回 None，被「空值兜底」静默补成「/」，看起来跟「价册原表为空」一模一样；而 QC 的
    逐格回源核对又以同一份 recs 为基准（自证），于是整表自检全过、表却是错的。
    凡是渲染池里有非价册原文派生记录（恢复/补捞/目录记录/手工构造），出表前必须调它。
    """
    pids = [p for p in (pids or recs.keys()) if p in recs]
    base = _base_keys(recs, pids)
    miss = {}
    for p in pids:
        r = recs[p]
        bad = [h for h in TPL if h not in ('序号', '产品图片') and h in base and h not in r]
        if bad:
            miss[p] = bad
    return miss


def cell_value(r, h):
    """价册记录 → 模板单元格值（序号、产品图片由渲染层单独处理，这里返回 None）。

    渲染与质检共用这一个函数：口径只写一处，QC 不可能比渲染"宽松"。
    """
    if h in ('序号', '产品图片'):
        return None
    if h == '京东/顺丰代发价':
        v = r.get('京顺代发价')
        return v if v is not None else str(r.get('_k_raw') or '/')
    if h == '代发价':
        v = r.get('代发价')
        if v is None:
            # 价册里写「不代发」这类有含义状态：保留原文，不能当空值
            raw = str(r.get('_j_raw') or '').strip()
            return raw if raw and raw.lower() not in ('/', 'nan', 'none', '—') else '/'
        return v
    if h == '税率':
        return _tax_rate(r.get('税率'))
    v = r.get(h)
    return None if v == '' else v


def build_tier_sheet(wb, name, combos, recs, images, compat=False):
    """一个档位一张工作表：表头 23 + 2 列 + 每个方案一个纵向块。

    块 = 模板里的「序号合并 + 合计列合并」那一组：序号纵向合并（该档第几套），
    合计两列纵向合并、黄底、值 = ROUND(SUM(块内该列), 2)。
    compat=True 时用 openpyxl 锚定图片（Excel 兼容版），图片字节不重采样。
    """
    ws = wb.create_sheet(name)
    ws.sheet_view.zoomScale = ZOOM
    _detail_head(ws)

    # 本表渲染池的「应有字段」基准（见 _base_keys）：用来分辨「原表为空」与「装配丢字段」
    _pids = [it['pid'] for cb in combos for it in cb['items'] if it['pid'] in recs]
    _base = _base_keys(recs, _pids)
    _missing = {}

    row, spans, bufs = DATA_START, [], []
    for seq, cb in enumerate(combos, 1):
        start = row
        for it in cb['items']:
            r = dict(recs[it['pid']])
            note = str(r.get('备注') or '')
            for j, h in enumerate(TPL, 1):
                v = cell_value(r, h)
                c = ws.cell(row=row, column=j)
                if v is not None:
                    c.value = v
                c.font = BF
                c.border = BORDER
                c.alignment = LEFT if h in ('品名', '内配', '链接', '备注',
                                           '大类', '税收编码', '产品尺寸') else CEN
                if h == '条形码':
                    c.number_format = '@'         # 条形码必须文本，否则会掉成科学计数
                elif h == '税率':
                    c.number_format = '0%'
                if h == '备注' and '独家定制' in note:
                    c.fill = HL_FILL              # 价册里「独家定制」就是绿底

            # 空值兜底：除序号/图片锚定格，空一律补「/」（用户 2026-11-16 口径）
            # ⚠️ 2026-12-10 修：这里必须区分两种「空」——
            #   key 存在、值为空 → 价册原表本来为空，补「/」正确；
            #   key 不存在     → 记录装配时把字段丢了（恢复/补捞/目录记录/手工构造），补「/」会
            #                    把它伪装成「原表为空」，且 QC 逐格回源核对用同一份 recs 做基准
            #                    （自证），永远抓不到。所以这类必须记账并在表末 warn，不许静默。
            for j, h in enumerate(TPL, 1):
                if h in ('序号', '产品图片'):
                    continue
                if ws.cell(row=row, column=j).value is None:
                    if h in _base and h not in r:
                        _missing.setdefault(it['pid'], []).append(h)
                    ws.cell(row=row, column=j).value = '/'

            img = images.get(it['pid'])
            if img and not compat:
                c = ws.cell(row=row, column=TPL.index('产品图片') + 1,
                            value=f'=_xlfn.DISPIMG("{img["id"]}",1)')
                c.alignment = CEN
            elif img and compat:
                buf = io.BytesIO(img['data'])
                bufs.append(buf)
                xi = XLImage(buf)                      # 原始字节，不缩放不重编码
                xi.width, xi.height = img['px']
                ws.add_image(xi, f'{IMG_COL}{row}')
            link = str(r.get('链接') or '')
            if link.startswith('http'):
                c = ws.cell(row=row, column=TPL.index('链接') + 1)
                c.hyperlink = link
                c.value = link
                c.font = LINK_F
                c.alignment = LEFT
            # 行高（2026-12-01 固定口径 18）：照模板一律 ROW_H=80，不再按内配文字加高
            # （D 列 9.14 宽装不下长内配是模板固有结果；要完整显示只能放宽 D 列或加高行，需先问用户）。
            # rules.other.row_height = "auto" 才回到「按折行数加高」的旧行为。
            if ROW_MODE == 'auto':
                base = ROW_H if img else ROW_H_MIN
                ws.row_dimensions[row].height = max(base, round(_row_need(ws, row, len(COLS)) * 16 + 24, 1))
            else:
                ws.row_dimensions[row].height = ROW_H
            row += 1
        spans.append((seq, start, row - 1))

    for seq, a, b in spans:
        # 序号：纵向合并，值 = 该档第几套（模板 A2:A4 就是一个合并块）
        ws.cell(row=a, column=1, value=seq)
        for rr in range(a, b + 1):
            c1 = ws.cell(row=rr, column=1)
            c1.alignment, c1.font, c1.border = CEN, BF, BORDER   # 先刷样式再合并
        if b > a:
            ws.merge_cells(start_row=a, start_column=1, end_row=b, end_column=1)
        # 两列合计：纵向合并 + 黄底 + ROUND(SUM(块内该列),2)（源列 = 价格列 + 市场价）
        for k, src in enumerate(SUM_SRC):
            col = len(TPL) + k + 1
            letter = get_column_letter(TPL.index(src) + 1)
            for rr in range(a, b + 1):
                cc = ws.cell(row=rr, column=col)
                cc.font, cc.fill, cc.alignment, cc.border = BF, SUM_FILL, CEN, BORDER
            ws.cell(row=a, column=col, value=f'=ROUND(SUM({letter}{a}:{letter}{b}),2)')
            if b > a:
                ws.merge_cells(start_row=a, start_column=col, end_row=b, end_column=col)
        # 每套方案末行加一条中粗下边框：模板只有细边框，这里只加粗分隔线，读表能一眼看出分组
        for j in range(1, len(COLS) + 1):
            ws.cell(row=b, column=j).border = Border(left=THIN, right=THIN, top=THIN, bottom=MED)

    # 记录装配丢字段 → 表末 warn（2026-12-10）。这类不是价册原表为空，必须回源补齐后重跑。
    if _missing:
        _REC_MISSING.update(_missing)
        _tot = sum(len(v) for v in _missing.values())
        print(f'[warn] 本表 {len(_missing)} 款记录缺少价册字段（key 不存在，非原表为空），'
              f'共 {_tot} 格已被「/」占位：')
        for _pid, _fs in list(_missing.items())[:5]:
            _r = recs.get(_pid) or {}
            print(f'        {_pid} {str(_r.get("品牌") or "")} '
                  f'{str(_r.get("品名") or "").replace(chr(10), "")[:24]} → 缺 {"、".join(_fs)}')
        print('        ↑ 这些字段价册原文多半有值。请按 _src/_sheet/_row 回 products.jsonl 补齐后重跑，'
              '不要在交付表里手填。')
    return ws, bufs


def snapshot_line(snap):
    """把数据源快照信息压成一行，写进「规则与校验」表，交付后能自证数据新鲜度"""
    if not snap:
        return None
    items = snap.get('items') or []
    if not items:
        return None
    parts = []
    for it in items:
        ts = it.get('fetched_at') or ''
        try:
            label = datetime.fromisoformat(str(ts)).strftime('%m-%d %H:%M')
        except ValueError:
            label = str(ts)[:16] or '未知'
        parts.append(f"{it.get('tag', '?')} {label}")
    ttl = snap.get('ttl_hours', 2)
    ages = [it.get('age_hours') for it in items if it.get('age_hours') is not None]
    oldest = max(ages) if ages else 0
    if snap.get('online') is False:
        return ('数据快照：%s（本地副本最后修改时间；距今最旧 %.1f 小时，在线源保鲜阈值 %s 小时）'
                % (' / '.join(parts), oldest, ttl))
    if snap.get('mode') == 'mirror':
        return ('数据快照：%s（本地快照拉取时间；每 %s 小时覆盖一版，距今最旧 %.1f 小时）'
                % (' / '.join(parts), ttl, oldest))
    return ('数据快照：%s（在线价册拉取时间；距今最旧 %.1f 小时，保鲜阈值 %s 小时）'
            % (' / '.join(parts), oldest, ttl))


def stale_line(snap):
    if not snap:
        return None
    ttl = snap.get('ttl_hours', 2)
    bad = [it.get('tag') for it in (snap.get('items') or [])
           if (it.get('age_hours') or 0) > ttl or it.get('status') == 'STALE']
    if not bad:
        return None
    return '⚠ 注意：%s 已超过 %s 小时保鲜阈值，本表按用户确认使用旧快照，定稿前应重新拉取在线文档。' % (
        '、'.join(bad), ttl)


def gift_visual_counts(o):
    """读礼品装视觉清单的 counts（只读）；清单缺失/损坏时返回空 dict，不抛错。"""
    root = Path(__file__).resolve().parent.parent
    vf = str(o.get('gift_visual_file') or '')
    if not vf:
        try:
            sel = json.loads((root / 'assets' / 'selection.json').read_text(encoding='utf-8'))
            vf = str((sel.get('gift_visual') or {}).get('result_file') or '')
        except (OSError, ValueError):
            pass
    if not vf:
        return {}
    p = Path(vf)
    if not p.is_absolute():
        p = root / p
    try:
        data = json.loads(p.read_text(encoding='utf-8-sig'))
    except (OSError, ValueError):
        return {}
    if isinstance(data, dict) and isinstance(data.get('counts'), dict):
        return data['counts']
    rows = (data.get('records') if isinstance(data, dict) else data) or []
    if rows:
        try:
            import gift_visual
            cfg = gift_visual.load_config()
            got = {}
            for r in rows:
                if not isinstance(r, dict):
                    continue
                st, _ok = gift_visual.get_gift_status(r, {}, cfg)
                got[st] = got.get(st, 0) + 1
            return got
        except (ImportError, ValueError):
            pass
    return {}


def selection_lines(combos, rules, recs=None):
    """「规则与校验」表里的选品口径章节（用户 2026-11-22 / 11-23 的固定规则，逐条自证）。"""
    meta = combos.get('meta') or {}
    sel = meta.get('selection') or {}
    o = rules.get('other') or {}
    out = [('四、选品口径（固定规则，每次生成都执行）', True)]

    # 固定口径50（2026-12-12 修订）：预估闸门状态由 run_pipeline 写进
    # rules.normalized.json 的 _estimate_gate；说明页必须如实披露「已预估 / 未预估」。
    # 没有该键时按 rules.other.estimate_gate 保守推断，不谎称「已通过」。
    _eg = rules.get('_estimate_gate') or {}
    _eg_status = str(_eg.get('status') or '').lower()
    _eg_reason = str(_eg.get('reason') or '')
    if _eg_status == 'passed':
        out.append(('· 正式跑前预估闸门：已通过（多档/多场景任务，estimate-only 退出码 0，'
                    '各场景可出满、无固定套预算冲突）。预估数字仅作内部决策依据，非交付承诺。', False))
    elif _eg_status == 'off':
        out.append(('· 正式跑前预估闸门：本版未做正式跑前预估（用户拍板关闭：%s）——'
                    '按固定口径 50 如实披露。' % (_eg_reason or 'other.estimate_gate=false'), False))
    elif _eg_status == 'failed':
        out.append(('· 正式跑前预估闸门：未通过（%s）；本版不应进入正式交付。'
                    % (_eg_reason or '预估未通过'), False))
    elif o.get('estimate_gate') is False:
        out.append(('· 正式跑前预估闸门：本版未做正式跑前预估（rules.other.estimate_gate=false）。', False))
    else:
        out.append(('· 正式跑前预估闸门：本任务未触发多档/多场景强制预估（或未走 run_pipeline 闸门）；'
                    '如需预估可先跑 gen_combo.py --estimate-only。', False))

    # 固定口径 51/52（2026-12-11）：两个可选开关打开时必须在说明页点名，不得漏披露。
    if meta.get('anchor_scene_sets') or o.get('anchor_scene_sets'):
        anchors = [s for s in (combos.get('sets') or [])
                   if str(s.get('fixed_id') or '').startswith('AS0')]
        mains = []
        for s in anchors:
            mi = next((it.get('brand') for it in (s.get('items') or []) if it.get('is_main')), '')
            if mi:
                mains.append(str(mi))
        out.append(('· 【场景化锚点套已开启】（可选开关，本次点名）：固定套主品改为随场景需求出方案——'
                    '主品 %s，配品随各自场景品类（避开同族）、各出 1 套、预算跟随档位；'
                    '与上海套 S01/春节套 F01-F03/品牌套 B01-B03 相互独立、互不顶替。'
                    % ('/'.join(mains) if mains else '周黑鸭/袋鼠先生/特诺娜'), False))
    if meta.get('main_item_unique_only') or o.get('main_item_unique_only'):
        main_names, sub_names = [], []
        for s in (combos.get('sets') or []):
            for it in (s.get('items') or []):
                (main_names if it.get('is_main') else sub_names).append(str(it.get('name') or ''))
        from collections import Counter as _C
        sub_dups = [n for n, c in _C(sub_names).items() if c > 1]
        out.append(('· 【主品唯一模式已开启】（可选开关，本次点名）：同一档位只看主品不重复，'
                    '每套主品各不相同；副品允许跨套复用——本版副品复用 %d 个（%s）。'
                    '套内性质族/品牌不重复、场景簇、售罄、倍率、Σ市场价门槛等硬约束一律不放宽；'
                    '默认 L0-3「同档位全品名唯一」口径本次未启用。'
                    % (len(sub_dups), '/'.join(sub_dups[:3]) if sub_dups else '本版副品未重复'), False))
        # 固定口径 65（2026-12-13 用户发现）：主品单品/品名全局独占 + 副品限套披露。
        #   必须在说明页点名，否则读者看到「某品牌又出现」会以为没管（其实只是不同规格/不同品名）。
        if meta.get('main_pid_exclusive'):
            _mp = [next((str(it.get('brand')) for it in (s.get('items') or [])
                         if it.get('is_main')), '') for s in (combos.get('sets') or [])]
            _capv = meta.get('sub_item_max_sets')
            if _capv is None:
                _capv = o.get('sub_item_max_sets')
            try:
                _cap = int(float(_capv or 0))
            except (TypeError, ValueError):
                _cap = 0
            try:
                _bmax = int(float(o.get('brand_max_sets') or 3))
            except (TypeError, ValueError):
                _bmax = 3
            out.append(('· 【主品品名全局独占已开启】（固定口径 65，用户点名）：主品一旦选定，'
                        '整份交付内不再作为副品出现在其他方案（同品名不同规格也算重复）；'
                        '本版主品 %s 各只出现 1 次。%s'
                        % ('/'.join([x for x in _mp if x]) or '见总表',
                           ('副品同样限套：任一非主品件最多出现 %d 套。' % _cap) if _cap else
                           '副品之间仍允许跨套复用（受同品牌 %d 套上限约束）。' % _bmax), False))
        # 固定口径 62②③：三层角色 + 主品智能选 + 按场景常开的披露
        if meta.get('role_tier') or meta.get('main_item_auto_pick') or meta.get('main_unique_auto_opened'):
            _rm = meta.get('role_map') or {}
            _parts = []
            if meta.get('main_item_auto_pick'):
                _parts.append('主品按「品牌知名度+双标签+价格」打分自动选（价册无销量字段，暂未纳入）')
            if meta.get('main_unique_auto_opened'):
                _parts.append('本任务为礼盒场景，主品唯一按场景自动开启')
            if meta.get('role_tier'):
                _parts.append('三层角色：' + ('；'.join('%s=%s' % (k, v) for k, v in _rm.items())
                                          if _rm else 'main 严格唯一 / sub 品牌分散 / other 放行'))
            out.append(('· 【主品智能选·三层角色已开启】（固定口径 62）：' + '；'.join(_parts) + '。'
                        '硬约束（场景簇/性质族/倍率/售罄/Σ市场价）一律不放宽。', False))
        # 固定口径 63：固定套配槽角色继承 + 主品副品展示排序
        if meta.get('fixed_slot_role_inherit') or meta.get('role_item_order'):
            _p63 = []
            if meta.get('fixed_slot_role_inherit'):
                _p63.append('固定套配槽按品类关键词继承 main/sub/other 角色，纳入三层唯一性'
                            '（此前固定套配槽默认 other 全放行，导致坚果/糕点跨套复用）')
            if meta.get('role_item_order'):
                _p63.append('每套按【主品第一、副品第二、其他殿后】展示，组内保持原序'
                            '（只改展示顺序，不改选品/唯一性/枚举）')
            out.append(('· 【品牌唯一增强·主副品排序已开启】（固定口径 63）：'
                        + '；'.join(_p63) + '。', False))

    lo, hi = sel.get('item_ratio_min'), sel.get('item_ratio_max')
    if lo is None and hi is None:
        out.append(('· 单件倍率：未设门槛。', False))
    else:
        items = [it for cb in combos.get('sets') or [] for it in cb.get('items') or []]
        bad = []
        for it in items:
            k, m = it.get('k'), it.get('m')
            if not k or not m:
                continue
            # 单件倍率的定义是 市场价 ÷ 代发价（与 gen_combo 的硬门槛同一个口径）。
            # it['k'] 是本单成本口径（可能是集采价/京顺），直接拿它算会在「集采口径」的单子里
            # 虚报越界（如市场价198÷集采59=3.36），所以优先回产品池取代发价。
            _df = None
            if recs:
                _r = recs.get(it.get('pid')) or {}
                try:
                    _df = float(_r.get('代发价'))
                except (TypeError, ValueError):
                    _df = None
            ra = (m / _df) if _df else (m / k)
            if (lo is not None and ra < float(lo) - 1e-6) or (hi is not None and ra > float(hi) + 1e-6):
                bad.append(it.get('name'))
        out.append(('· 单件倍率：每件商品「市场价 ÷ 代发价」必须落在 %s ~ %s —— 低于下限赚不到钱、'
                    '高于上限报价虚高卖不动，两头都不进方案。本版逐件复算 %d 件，%s。'
                    % (lo, hi, len(items),
                       '全部在区间内' if not bad else '越界 %d 件（%s）' % (len(bad), '、'.join(
                           str(x)[:12] for x in bad[:3]))), False))
        out.append(('  （口径说明：套装倍率 ≥ %s 是整体价值感下限，与单件倍率是两个独立门槛，同时生效。）'
                    % (rules['price'].get('ratio_min') or 0), False))

    allow = sel.get('brand_allow') or []
    if allow:
        anc = sel.get('brand_allow_anchor') or []
        out.append(('· 可识别品牌：只保留消费者能认出的品牌（全国知名 + 区域老字号 + 自家独家定制主推），'
                    '共 %d 个；白名单外的白牌、代工牌不进方案。'
                    % len(allow), False))
        if anc:
            out.append(('  固定套锚点品牌（用户点名，自动放行）：%s。' % '、'.join(anc), False))
        br = ((sel.get('mark_slots') or {}).get('brand_relaxed') or [])
        if br:
            out.append(('  以下槽位在价册里只有白名单外品牌，已放宽到全品牌选品（否则该品类无货）：%s。'
                        % '、'.join(br), False))

    # rules 未显式写 gift_only 时，回退到 gen_combo 写进 meta 的实际生效值；
    # 不能把“继承全局默认开启”误显示成“本次已关闭”。
    gift_on = bool(o.get('gift_only', sel.get('gift_only', False)))
    # 固定口径 47：装型模式（槽位级 pack_type）披露，优先于全局礼品装说明。
    _pt = sel.get('pack_type') or {}
    if _pt.get('active'):
        _slots = _pt.get('slots') or []
        _by_pt = {}
        for _x in _slots:
            _by_pt.setdefault(_x.get('pack_type') or 'any', []).append(
                '%s·%s' % (_x.get('scene') or '', _x.get('slot') or ''))
        _desc = '；'.join('%s：%s' % (k, '、'.join(v)) for k, v in _by_pt.items())
        _n_prac = sum(1 for cb in combos.get('sets') or [] for it in cb.get('items') or []
                      if it.get('pack_type') == 'practical')
        _n_gift = sum(1 for cb in combos.get('sets') or [] for it in cb.get('items') or []
                      if it.get('pack_type') == 'gift')
        out.append(('· 装型口径（pack_type，槽位级）：不再全局只留礼盒，礼盒套与实用套装同档位同工作表。'
                    '槽位声明 %s；本版逐件落礼盒 %d 件 / 实用 %d 件。'
                    '实用装按品名规格词（kg/L/桶/袋/大米/花生油等）识别，'
                    '倍率/白名单/售罄/场景簇/性质族/品名唯一/双标签等硬门槛照常执行。'
                    % (_desc or '见各槽位', _n_gift, _n_prac), False))
    if gift_on and not _pt.get('active'):
        _gw = o.get('gift_words') or sel.get('gift_words') or ['礼盒', '礼袋', '提篮', '礼包', '福袋']
        # 视觉补充升 L1 默认（2026-12-09）：rules 传原始文件时 o 里没有该键，回退读全局默认；
        # 显式 gift_visual_mode=off 时下面这段保持原样，逐字节不变。
        _gvm = o.get('gift_visual_mode')
        if _gvm is None or str(_gvm).strip() == '':
            try:
                _sel = json.loads((Path(__file__).resolve().parent.parent / 'assets' /
                                   'selection.json').read_text(encoding='utf-8'))
                _gvm = (_sel.get('gift_visual') or {}).get('mode') or 'off'
            except (OSError, ValueError):
                _gvm = 'off'
        if str(_gvm).strip().lower() != 'off':
            _neg = o.get('gift_visual_negative_words') or (
                '散装', '袋装', '罐装', '瓶装', '单品', '散称', '裸装', '称重')
            _n = int(gift_visual_counts(o).get('双信号准入') or 0)
            out.append(('· 礼品装口径（视觉补充试点已开启）：文字肯定（品名含「%s」）优先；'
                        '文字一票否决（品名含「%s等」）视觉不得推翻；中性存疑款经「字段召回+视觉确认」'
                        '双信号捞回 %d 件（取视觉清单 counts.双信号准入）。视觉判定只补充礼品装身份，'
                        '不豁免倍率/白名单/售罄/场景簇/性质族/品名唯一/双标签等任何硬门槛。'
                        % ('/'.join(_gw), '/'.join(_neg[:3]), _n), False))
        else:
            _items = [it for cb in combos.get('sets') or [] for it in cb.get('items') or []]
            _gift_bad = sum(1 for it in _items if not any(
                w in str((recs or {}).get(it.get('pid'), {}).get('品名') or it.get('name') or '')
                for w in _gw))
            out.append(('· 礼品装口径：默认只用品名含「%s」的产品，纯散装/罐装/袋装剔除；'
                        '本版逐件回源复算 %d 件，非礼品装 %d 件。'
                        % ('/'.join(_gw), len(_items), _gift_bad), False))
    elif not _pt.get('active'):
        out.append(('· 礼品装口径：本次已关闭（实际生效 gift_only=false）。', False))

    marks = sel.get('mark_prefer') or []
    if marks:
        msl = sel.get('mark_slots') or {}
        items = [it for cb in combos.get('sets') or [] for it in cb.get('items') or []]
        n_mark = sum(1 for it in items if it.get('mark') == 0)
        n_known = sum(1 for it in items if it.get('mark') == 1)
        if int(msl.get('tier_count') or 0) >= 4:
            n_exclusive = sum(1 for it in items if it.get('mark') == 1)
            n_brand = sum(1 for it in items if it.get('mark') == 2)
            if o.get('mark_order_legacy'):
                _t4 = ('①【独家】+【入仓】双标签 → ②仅【独家】 → ③知名品牌 → ④其他合适搭配'
                       '（旧四档口径，rules.other.mark_order_legacy=true 本次恢复）')
            else:
                _t4 = ('①【独家】+【入仓】双标签 → ②仅【入仓】 → ③仅【独家】 → ④标品'
                       '（2026-12-16 新默认，入仓优先于独家）')
            out.append(('· 选品四档优先：%s。槽位最优档够件数就只用最优档，不够才逐档补齐；'
                        '跨方案先逐档比较件数，同档再按原有评分与品牌覆盖规则。' % _t4, False))
            if (sel.get('top_priority') or {}).get('dual_brand_tier_first', True):
                out.append(('· 双标签内品牌知名度：四档优先级不变；第0档【独家】+【入仓】内部'
                            '先按品牌知名度 S＞A＞B，同级品牌内再比较倍率、价格与搭配条件。'
                            '不跨档用大牌顶替双标签；单件倍率 1.2~3.0 仍是硬门槛。', False))
            reuse = sel.get('reuse') or {}
            _first_n = max(0, int(o.get('dual_first_sets', 2)))
            if _first_n:
                _fs = str(reuse.get('dual_first_scope') or reuse.get('dual_brand_scope') or 'scenario')
                _fl = {'tier': '同一 Sheet/档位', 'run': '整份交付', 'scenario': '同一套餐/场景'}.get(_fs, _fs)
                out.append(('· 前两套全双标签：%s前 %d 套非固定方案必须全部为【独家】+【入仓】；'
                            '第 %d 套起才允许仅独家、知名品牌及其他合适搭配；候选不够少出套数，固定套豁免。'
                            % (_fl, _first_n, _first_n + 1), False))
            else:
                out.append(('· 前两套全双标签：本次已关闭（rules.other.dual_first_sets=0）；'
                            '四档优先与第0档【独家】+【入仓】评分照旧生效，'
                            '仅不再强制前两套每件均为双标签。', False))
            if reuse.get('dual_brand_unique', True):
                _ds = reuse.get('dual_brand_scope') or 'scenario'
                _dl = {'tier': '同一 Sheet/档位', 'run': '整份交付', 'scenario': '同一套餐/场景'}.get(_ds, _ds)
                out.append(('· 双标签品牌去重：%s内，选中【独家】+【入仓】产品后，后续方案跳过该品牌；'
                            '不同档位互不影响，固定套锚点豁免。' % _dl, False))
            if o.get('mark_order_legacy'):
                _l4 = ('  本版：方案内 双标签 %d 件 / 仅独家 %d 件 / 知名品牌 %d 件 / 其他 %d 件'
                       '（共 %d 件）' % (n_mark, n_exclusive, n_brand,
                                        len(items) - n_mark - n_exclusive - n_brand, len(items)))
            else:
                _l4 = ('  本版：方案内 双标签 %d 件 / 仅入仓 %d 件 / 仅独家 %d 件 / 标品 %d 件'
                       '（共 %d 件）' % (n_mark, n_exclusive, n_brand,
                                        len(items) - n_mark - n_exclusive - n_brand, len(items)))
            out.append((_l4 + '；槽位收敛到第 0/1/2/3 档 %d/%d/%d/%d 个，回退 %d 个。'
                        % (msl.get('narrowed_l0', 0), msl.get('narrowed_l1', 0),
                           msl.get('narrowed_l2', 0), msl.get('narrowed_l3', 0),
                           msl.get('fallback', 0)), False))
            _scap = o.get('standard_cap_ratio')
            if _scap is not None and float(_scap) > 0:
                out.append(('· 标品占比上限（2026-12-16 新默认）：每套标品（非独家非入仓）件数'
                            ' ≤ floor(本套件数×%.2f)，三端硬约束（枚举剪枝 + 质检独立复算）；'
                            '设 standard_cap_ratio=0 可本次关闭。' % float(_scap), False))
            out.append(('· 用户点名禁售（代码层全局硬排除）：备注含「售完即止」、品名含'
                        '「每日缤纷枣795g」的产品一律不用，rules 覆盖不了。', False))
            lay = [x for x in (msl.get('layers') or []) if x.get('fallback')]
            if lay:
                out.append(('  以下槽位优先档凑不出预算内组合，已回退到全量候选：%s。'
                            % '、'.join('%s（%s）' % (x.get('slot'), x.get('layer')) for x in lay), False))
        elif msl.get('three_tier'):
            _cond = '两个标签必须同时命中' if o.get('mark_require_all') else '任一标签命中即可'
            _lbl = str(o.get('mark_label') or '定制/入仓')
            out.append(('· 选品三层优先【最高优先级】：【%s】（%s）→ 知名品牌 → 其他产品填充。'
                        '槽位里有标记款就只用标记款；凑不出件数时用「标记款＋知名品牌」补齐；'
                        '还不够才用其他产品填充（多出现在「该品类只有白牌」的放宽槽位）。'
                        '同一档位跨方案挑选时，先比标记件数、再比评分。'
                        % ('】【'.join(marks), _cond), False))
            out.append(('  本版：%d 个槽位中收敛到%s %d 个、%s＋知名品牌 %d 个、'
                        '回退其他产品 %d 个；方案内 标记款 %d 件 / 知名品牌 %d 件 / 其他 %d 件（共 %d 件）。'
                        % (msl.get('slots', 0), _lbl, msl.get('narrowed_l0', 0), _lbl,
                           msl.get('narrowed_l1', 0),
                           msl.get('fallback', 0), n_mark, n_known,
                           len(items) - n_mark - n_known, len(items)), False))
            lay = [x for x in (msl.get('layers') or []) if x.get('fallback')]
            if lay:
                out.append(('  以下槽位标记款凑不出组合，已回退到全量候选：%s。'
                            % '、'.join('%s（%s）' % (x.get('slot'), x.get('layer')) for x in lay), False))
        else:
            out.append(('· 【%s】优先：备注含这些标记的产品（独家定制 / 入仓主推）先上，'
                        '槽位里有标记货就只用标记货，凑不出组合才用其他产品填充。'
                        % '】【'.join(marks), False))
            out.append(('  本版：%d / %d 个槽位收敛到标记款，回退 %d 个；方案内带标记 %d / %d 件。'
                        % (msl.get('narrowed', 0), msl.get('slots', 0), msl.get('fallback', 0),
                           n_mark, len(items)), False))

    # 同等级品牌组合（用户 2026-12-02）：一套里的品牌优先同一知名度等级
    if sel.get('brand_tier_group'):
        _order = [str(x).upper() for x in (sel.get('brand_tier_order') or ['S', 'A', 'B'])]
        _same, _mixed, _lv = 0, 0, {}
        for cb in combos.get('sets') or []:
            if cb.get('fixed'):
                continue
            ts = {str(it.get('tier') or '').upper() for it in (cb.get('items') or [])}
            ts.discard('')
            if len(ts) <= 1:
                _same += 1
                t = next(iter(ts), '') or '未评级'
                _lv[t] = _lv.get(t, 0) + 1
            else:
                _mixed += 1
        out.append(('· 同等级品牌组合【本次口径】：一套里的品牌优先同一知名度等级；'
                    '同级凑不出时按 %s 逐级回退，三级都不行才自由搭配（混级）。'
                    '固定套锚点为用户点名，不参与本规则。' % '→'.join(_order), False))
        out.append(('  本版：同级套 %d 套（%s），混级套 %d 套。'
                    % (_same, '、'.join('%s %d 套' % (k, v) for k, v in sorted(_lv.items())),
                       _mixed), False))

    # 选品不看链接（用户 2026-11-23）：礼品渠道，不做京东/淘宝这类公域平台
    lk = sel.get('links') or {}
    if lk.get('require'):
        out.append(('· 选品与链接：本次按 rules 要求只取有链接的商品（非常规口径）。', False))
    else:
        out.append(('· 选品不看链接：礼品渠道口径——不要求商品有链接、不核验京东/淘宝等公域平台是否有货；'
                    '明细表「链接」列照价册原样展示，仅供参考。', False))

    # 低倍率兜底（用户 2026-11-23）：没有好方案时品牌优先 + 出两套备选
    lr = sel.get('low_ratio') or {}
    lr_sc = lr.get('scenes') or []
    if lr_sc:
        out.append(('· 低倍率兜底（软门槛 %s 倍）：以下场景可达倍率偏低，已改按「知名品牌优先 → 市场价性价比」'
                    '排序，并尽量给 %s 套供选择，不硬凑一套交差。'
                    % (lr.get('floor'), lr.get('alts') or 2), False))
        for x in lr_sc:
            out.append(('  %s：可达最高 %.2f 倍 → 本版出 %d 套。'
                        % (x.get('scene') or '场景%d' % x.get('index', 0),
                           float(x.get('best') or 0), int(x.get('sets') or 0)), False))
    else:
        out.append(('· 低倍率兜底：本次各场景可达倍率都在软门槛（%s 倍）以上，未触发。'
                    % (lr.get('floor') or 2.0), False))

    ru = sel.get('reuse') or {}
    tp = sel.get('top_priority') or {}
    name_hard = bool(tp.get('name_unique_hard', True))
    if ru:
        scope_txt = '同一场景内' if ru.get('scope') == 'scenario' else '整份交付内'
        if ru.get('relax_level'):
            out.append(('· 品名/品牌：%s优先不同品名、不同品牌的商品；本版候选不够，'
                        '已按「其次才用重复产品」放宽——重复品名 %d 个、重复单品 %d 个（仅用于补足套数）。'
                        % (scope_txt, len(ru.get('name_dups') or []),
                           len(ru.get('item_dups') or [])), False))
        elif name_hard:
            out.append(('· 品名唯一（最高优先级，与「一个方案只服务一个场景」同级）：%s普通方案之间同一【品名】只出现一次'
                        '（同品名不同规格也算重复）；候选不够时宁可少出套数，也不放宽复用。'
                        '固定套按主品独立成组，不参与跨套唯一；套内唯一照旧。'
                        % scope_txt, False))
        else:
            out.append(('· 品名/品牌：%s优先不同品名、不同品牌的商品，没有发生复用。' % scope_txt, False))
        sf = ru.get('shortfall') or []
        if sf:
            out.append(('  本版因品名唯一少出了套数：%s（这是最高优先级规则的代价，'
                        '要更多套请换槽位品类或拆档位，不要放宽复用）。'
                        % '、'.join('%s 配额 %d 实出 %d' % (x.get('scene'), x.get('quota'), x.get('got'))
                                   for x in sf), False))
        if ru.get('marked_items') and (sel.get('mark_prefer') or []):
            out.append(('  同一档位【定制】占比：%d / %d 件（%s）。'
                        % (int(ru['marked_items']), int(ru.get('items') or 0),
                           '按定制件数前置挑选' if tp.get('mark_first', True) else '按评分挑选'), False))

    # 2026-12-04 固定口径 21：三条招牌口径自动披露（前面口径生效但说明页没写，
    # 就是口径没落地——这里从 meta 读，确保开关一开说明页就有痕）。
    db = sel.get('dual_brand') or {}
    if db.get('tag_filter'):
        out.append(('· 【独家】+【入仓】双标签（用户口径①）：正常档位每件商品备注必须同时含'
                    '【独家】【入仓】，作为场景级硬过滤；固定套不受此限。', False))
    if db.get('rank_by_brand_tier'):
        out.append(('· 不按价格倍率排序、按品牌知名度等级 S＞A＞B 优先（用户口径②）：'
                    '倍率 1.2~3.0 只保留为硬门槛，不再决定谁排前面；固定套不受此限。', False))
    if str(db.get('name_unique_scope') or '') == 'run':
        out.append(('· 露出更多不同产品/品牌（用户口径②③）：同一款商品整份交付只露一次；'
                    '品牌按等级优先 + 未露脸优先轮换（每品牌软上限 %s 套，不硬封顶以免砍套数）。'
                    % db.get('brand_max_sets', 2), False))
    db_scenes = ['全部档位'] if db.get('brand_unique_global') else list(db.get('brand_unique_scenes') or [])
    if db_scenes:
        out.append(('· 同档品牌不重复（用户口径③）：%s 内品牌不重复（硬约束）；'
                    '其余档位每套件数多、品牌池有限，维持轮换不硬封，避免把套数砍没了。'
                    % '、'.join(db_scenes), False))

    nat = meta.get('nature') or {}
    catalog = meta.get('catalog') or {}
    if catalog.get('enabled'):
        out.append(('· 主选品目录【默认选品来源】：分类版本 %s；本版 %d 件均从目录活跃池选出，'
                    '产品分类、场景标签、性质族按品名+内配复核结果执行；在线金山文档未修改。'
                    % (catalog.get('version') or '/', catalog.get('classified_items') or 0), False))
    items_all = [it for cb in combos.get('sets') or [] for it in cb.get('items') or []]
    if nat.get('enabled'):
        bad = []
        for cb in combos.get('sets') or []:
            seen = {}
            for it in cb.get('items') or []:
                k = it.get('nature') or ''
                if k:
                    seen[k] = seen.get(k, 0) + 1
            dup = {k: v for k, v in seen.items() if v > 1}
            if dup:
                bad.append(cb.get('no'))
        used = nat.get('used') or {}
        out.append(('· 产品性质【最高优先级，与「一个方案只服务一个场景」同级】：一款产品按【品名】归到 %s 个性质族之一'
                    '（糕点/饼干、肉制品、坚果炒货、食用油、牛奶乳品、茶水饮料、糖巧、蜜饯果干…），'
                    '同一套里不允许出现两件同性质的产品——不是只看【大类】，品名代表的大类同样算：'
                    '国济堂「步步糕升燕窝阿胶礼盒」大类挂的是营养保健食品，但它是阿胶糕，属糕点/烘焙面点族，'
                    '和烘焙糕点礼盒放同一套就算重复；阿明的猪肉脯虽被价册归在焙烤食品，按品名归肉制品族。'
                    '判定表在 assets/nature.rules.json；判不出来才退回大类（同大类仍不重复）。'
                    '这条没有兜底路径：候选不够就少出套数，不许混性质。'
                    % (nat.get('families') or '-'), False))
        out.append(('  本版逐套复算 %d 套，同性质重复 %s 套%s。'
                    % (len(combos.get('sets') or []), len(bad),
                       '' if not bad else '（%s）' % '、'.join(bad)), False))
        if used:
            top = sorted(used.items(), key=lambda x: -x[1])[:6]
            out.append(('  本版用到的性质族：%s（共 %d 族）。'
                        % ('、'.join('%s %d 件' % (nat.get('labels', {}).get(k, k), v)
                                    for k, v in top), len(used)), False))
    else:
        if (nat or {}).get('subcat', True):
            sub_note = '只保留旧的「同大类不重复」判定。'
        else:
            sub_note = ('连同旧版的「同大类不重复」也一并关闭'
                        '（本次按客户要求允许一个方案里放同品类多件），套内仍保留品牌唯一、品名唯一。')
        out.append(('· 产品性质：本次已关闭性质族去重（category.unique_nature=false），' + sub_note, False))

    # 固定套预算跟随档位（2026-12-09）+ 并入档位表（2026-12-10 优化1）：两件事分开披露
    fpf = meta.get('fixed_price_follow') or {}
    if fpf.get('mode') == 'follow':
        out.append(('· 固定套预算跟随档位【预算】：已开启——每个档位（%s）各展开一组固定套，'
                    '预算跟随档位区间、并入对应档位工作表（不再单独出「固定套」档）；'
                    '锚点品牌硬要求与 Σ市场价门槛不豁免；回退：rules.other 写 '
                    'fixed_sets_price_follow=false。'
                    % '/'.join(fpf.get('tiers') or []), False))
        out.append(('· 固定套并入档位表【工作表归属】：跟随模式下同预算一并并入'
                    '（不受 fixed_sets_merge_tier 影响）。', False))
    elif fpf:
        out.append(('· 固定套预算跟随档位【预算】：未生效——预算按 assets json 原配置价，'
                    '不跟随档位。', False))
        if fpf.get('merge_tier'):
            _assign = fpf.get('assignment') or []
            _assign_txt = '；'.join('%s「%s」→%s 档（依据 %s）'
                                    % (a.get('id'), a.get('name'), a.get('tier'),
                                       a.get('basis')) for a in _assign) or '（本版无可执行固定套）'
            out.append(('· 固定套并入档位表【工作表归属】：已开启（fixed_sets_merge_tier=true，'
                        '预算仍按原配置价，不跟随档位）——%s。' % _assign_txt, False))
        else:
            out.append(('· 固定套并入档位表【工作表归属】：关闭'
                        '（fixed_sets_merge_tier=false），固定套落独立「固定套」档、'
                        '预算按原配置价。——%s' % (fpf.get('reason') or '-'), False))

    fa = meta.get('fixed_always') or {}
    for f in fa.get('items') or []:
        rng = f.get('price_range') or ['-', '-']
        anc_txt = '、'.join(f.get('anchor_match') or []) or '-'
        produced = [cb['no'] for cb in combos.get('sets') or []
                    if cb.get('fixed_id') == f.get('id')]
        if f.get('status') == 'ok' and produced:
            out.append(('· 上海品牌套（%s「%s」）：每次生成方案都出 1 套，锚点 = %s，其余槽位锁定上海本地品牌；'
                        '本版 %s，%s %s~%s 元%s。'
                        % (f.get('id'), f.get('name'), anc_txt, '、'.join(produced),
                           _budget_word(f), rng[0], rng[1], _pf_tail(f)), False))
        else:
            out.append(('· 上海品牌套（%s「%s」）：本版未出套 —— %s（锚点 = %s，不拿别的品牌顶替）%s。'
                        % (f.get('id'), f.get('name'), f.get('reason') or '未产出', anc_txt,
                           _pf_tail(f)), False))
    out.append(('', False))
    return out


def slot_cond_lines(combos):
    """「规则与校验」表里的品类条件防呆章节（固定口径 39，2026-12-10）：
    披露自动纠正条数、剩余死条件与 guard 结论。"""
    sc = ((combos.get('meta') or {}).get('slot_cond') or {})
    out = []
    n_changed = int(sc.get('n_changed') or 0)
    n_dead = int(sc.get('n_dead') or 0)
    changes = sc.get('changes') or []
    dead = sc.get('dead') or []
    if not sc.get('enabled', True):
        out.append(('· 品类条件防呆：本次已关闭（other.slot_cond_normalize=false），未做自动纠正。', False))
        return out
    out.append(('· 品类条件防呆【固定口径 39】：品类字段（产品分类/大类/性质族/内含性质族）的 '
                '= / 含 / 在 条件按全活跃池归一化——自动纠正 %d 条、剩余死条件 %d 条'
                % (n_changed, n_dead), False))
    for c in changes:
        out.append(('    · %s → %s（%s，%s→%s 命中）'
                    % (c.get('before') or '-', c.get('after') or '-', c.get('kind') or '-',
                       c.get('hits_before', 0), c.get('hits_after', 0)), False))
    for d in dead:
        tag = '[SCOPE 探测·不闸门]' if d.get('scope_probe') else '[DEAD]'
        tail = ('scope 探测型 OR 备选，0 命中属正常未触发，不触发 abort'
                if d.get('scope_probe') else '仍 0 命中')
        out.append(('    · %s %s → %s（%s；字段 %s，建议真实取值 %s）'
                    % (tag, d.get('before') or '-', d.get('after') or '-', tail,
                       d.get('field') or '-', ' / '.join(d.get('suggest') or []) or '-'), False))
    return out


def season_lines(combos):
    """「规则与校验」表里的春节限定章节：窗口、模式、每组首选层与命中情况，逐条自证"""
    sea = (combos.get('meta') or {}).get('seasonal') or {}
    head = '五、春节限定优先（活动期生效）'
    if not sea.get('active'):
        reason = sea.get('reason') or '未配置/未生效'
        return [(head, True),
                ('本次未生效：%s。活动期为每年 11 月 15 日至次年 2 月 28 日。' % reason, False)]
    win = sea.get('window') or {}
    mode = str(sea.get('mode') or '')
    ms = sea.get('min_share')
    thr_txt = ('50%' if ms is None else '%.0f%%' % (float(ms) * 100))
    mode_txt = ('严格（条件触发）：只有该品类真的出现在方案里才要求用首选款——判定为槽位内该品类占比 ≥ %s；'
                '首选凑不出组合才回退并在此标注' % thr_txt
                if mode.startswith('strict') else
                '加分：首选层只加分不强制（本次为自动降级或按参数指定）')
    out = [(head, True),
           ('活动窗口 %s ~ %s（本版判定日 %s）；模式：%s'
            % (win.get('start'), win.get('end'), sea.get('today') or '-', mode_txt), False)]
    for g in sea.get('groups') or []:
        counts = g.get('counts') or {}
        lv0 = counts.get('0', 0)
        if str(g.get('applied') or 'strict') != 'strict':
            out.append(('· %s：本版未触发（该槽位此品类仅占 %.0f%%，低于 %s），'
                        '按其他品牌或标品正常选品，不做限制'
                        % (g.get('group'), float(g.get('share') or 0) * 100,
                           '%.0f%%' % (float(g.get('threshold') or 0.5) * 100)), False))
            continue
        if g.get('fallback'):
            tail = '；该组首选层凑不出组合，已按槽位回退（见备注）'
            out.append(('· %s：品类已出现（占该槽位 %.0f%%）→ 首选 = %s（可用 %s 款%s）%s'
                        % (g.get('group'), float(g.get('share') or 0) * 100,
                           g.get('label') or '-', lv0,
                           '，同组其他层级 %s 款' % (g.get('inside', 0) - lv0) if g.get('inside') else '',
                           tail), False))
        elif g.get('no_tier0'):
            out.append(('· %s：品类已出现（占该槽位 %.0f%%）→ 价册里该品类无指定款，'
                        '按「%s」选品（%s 款）'
                        % (g.get('group'), float(g.get('share') or 0) * 100,
                           g.get('label') or '其他品牌或标品',
                           g.get('counts', {}).get('1', 0)), False))
        else:
            out.append(('· %s：品类已出现（占该槽位 %.0f%%）→ 首选 = %s（可用 %s 款%s）'
                        % (g.get('group'), float(g.get('share') or 0) * 100,
                           g.get('label') or '-', lv0,
                           '，同组其他层级 %s 款' % (g.get('inside', 0) - lv0)
                           if g.get('inside') else ''), False))
    fs = sea.get('fixed_sets') or {}
    if fs.get('items'):
        out.append(('固定套（用户固定规则：春节方案里这几套必须各出 1 套，锚点不许换品牌顶替）：', False))
        out.append(('  口径：固定套按主品当普通方案独立成组，跨套品名/单品唯一不覆盖固定套'
                    '（与主方案、其他固定套互不占名额）；套内品名/品牌唯一、倍率等门槛照常。', False))
        for f in fs['items']:
            rng = f.get('price_range') or ['-', '-']
            anc_txt = ('、'.join(f.get('anchor_match') or []) or '-')
            if f.get('anchor_exclude'):
                anc_txt += '（排除 ' + '、'.join(f['anchor_exclude']) + '）'
            if f.get('status') == 'ok':
                out.append(('· %s「%s」→ 本版 %s 套；锚点 = %s；%s %s~%s 元%s'
                            % (f.get('id'), f.get('name'), f.get('sets'), anc_txt,
                               _budget_word(f), rng[0], rng[1], _pf_tail(f)), False))
            else:
                out.append(('· %s「%s」→ 本版未出套：%s；锚点 = %s；%s %s~%s 元%s'
                            % (f.get('id'), f.get('name'), f.get('reason') or '未产出',
                               anc_txt, _budget_word(f), rng[0], rng[1], _pf_tail(f)), False))
    elif fs:
        # 固定套未启用时不写进交付件：「按配置关闭」属于内部运行状态，客户看到只会困惑
        pass
    fb = (combos.get('meta') or {}).get('fixed_brand') or {}
    fb_items = fb.get('items') or []
    if fb_items:
        out.append(('品牌锚点固定套（按任务主题二选一，与上面春节三条固定套互不替代）：'
                    '本次主题 %s（%s）' % (fb.get('theme') or '-', fb.get('reason') or '-'), False))
        for f in fb_items:
            rng = f.get('price_range') or ['-', '-']
            anc_txt = ('、'.join(f.get('anchor_match') or []) or '-')
            if f.get('anchor_exclude'):
                anc_txt += '（排除 ' + '、'.join(f['anchor_exclude']) + '）'
        if f.get('status') == 'ok':
            out.append(('· %s「%s」→ 本版 %s 套；锚点 = %s；%s %s~%s 元%s'
                        % (f.get('id'), f.get('name'), f.get('sets'), anc_txt,
                           _budget_word(f), rng[0], rng[1], _pf_tail(f)), False))
        else:
            out.append(('· %s「%s」→ 本版未出套：%s；锚点 = %s；%s %s~%s 元%s'
                        % (f.get('id'), f.get('name'), f.get('reason') or '未产出',
                           anc_txt, _budget_word(f), rng[0], rng[1], _pf_tail(f)), False))
    out.append(('说明：品名去重口径见第三段（同一方案内品牌不重复）；限定规则只在品类出现时影响选品，'
                '不改动价册原价与原图。', False))
    return out


def scene_lines(combos, rules):
    """「规则与校验」第二段：场景模式 + 每个场景的结构/预算/出套数 + 场景簇 + 热门搭配"""
    c = rules['category']
    meta = combos.get('meta') or {}
    scns = meta.get('scenarios') or []
    sc_cl = meta.get('scene_cluster') or {}
    cl_lbl = {x['key']: x['label'] for x in sc_cl.get('clusters') or []}
    cl_lbl.update(sc_cl.get('labels') or {})

    def cluster_txt(sc):
        """场景簇：这套允许哪几簇、怎么判出来的（用户 2026-11-24 最高优先级规则）。"""
        mode = sc.get('cluster_mode') or ('subset' if sc.get('clusters') else 'single')
        if mode == 'off':
            return '不约束（显式豁免，允许跨场景）'
        if sc.get('clusters'):
            txt = '＋'.join(cl_lbl.get(k, k) for k in sc['clusters'])
        else:
            txt = '同一套只能一个簇'
        src = sc.get('cluster_source') or ''
        return txt + ('（%s）' % src if src else '')
    mode = meta.get('scene_mode') or ('multi' if len(scns) > 1 else 'single')
    out = [('二、场景与品类结构', True)]
    if mode == 'multi':
        out.append(('场景模式：单场景多方案——每套方案只服务一个使用场景（共 %d 个场景）。'
                    '各场景有各自的预算区间，等于各自的档位；同一场景内品名/单品不重复，'
                    '跨场景允许复用同一个牛奶、同一瓶油。' % len(scns), False))
    elif mode == 'single':
        out.append(('场景模式：单场景多套——所有方案服务同一个场景，槽位结构相同、选品不同，'
                    '预算区间共用。', False))
    else:
        out.append(('场景模式：未单独配置场景，沿用 category.slots 的单一结构出方案；'
                    '明细表「场景」列统一标为「综合」。', False))
    for sc in scns:
        slots = '、'.join(
            '%s×%s%s' % (x['name'], x['count'],
                         ('~%s' % x['count_max']) if x['count_max'] != x['count'] else '')
            for x in sc['slots'])
        note = '' if sc['sets'] else '（本版该场景未出方案：候选组合仅 %s 个，见第五节）' % sc.get('found', 0)
        mark = '〔固定套〕' if sc.get('fixed') else ''
        out.append(('· 场景%s「%s」%s：%s｜场景簇 %s｜槽位 %s｜该场景预算 %s~%s 元｜配额 %s 套，本版 %s 套%s'
                    % (mark, sc['name'], ('（%s）' % sc['scene']) if sc.get('scene') else '',
                       sc.get('desc') or '-', cluster_txt(sc),
                       slots,
                       sc['price_range'][0], sc['price_range'][1],
                       sc.get('max_sets', '-'), sc['sets'], note), False))
    if sc_cl.get('enabled', True) and scns:
        out.append(('场景簇规则（最高优先级：一个方案只服务一个场景）：米面粮油属于「%s」簇，'
                    '坚果/糕点/肉休食/饮料/糖巧属于「%s」簇，两者不放进同一套；'
                    '一套里的品类必须落在该场景声明的簇内，超出即整套作废（QC 按价册逐套复算）。'
                    '跨簇只允许固定套或场景显式声明，并在此逐条披露。'
                    % (cl_lbl.get('staple', '米面粮油·厨房刚需'),
                       cl_lbl.get('snack', '坚果糕点肉休食饮料·休闲待客')), False))
        skip = sc_cl.get('skipped') or []
        if skip:
            out.append(('  因簇规则跳过 %d 个场景（该场景里本来就没有这些品类，不拿别的场景的货硬凑）：%s。'
                        % (len(skip), '、'.join(str(x.get('name') or '') for x in skip)), False))
    hot = []
    for sc in scns:
        for h in sc.get('hot_pairs') or []:
            if h not in hot:
                hot.append(h)
    if hot:
        out.append(('热门搭配（同现即加分，每条 +0.10、单套最多 +0.20）：%s' % '、'.join(hot), False))
    excl = c.get('exclude') or []
    out.append(('排除条件：%s' % ('；'.join(excl) if excl else '无'), False))
    return out


def _quote_rule_text(p):
    """报价口径说明：与 gen_combo.calc_quote 保持一致（2026-12-01 修正）。"""
    if p.get('quote_fixed'):
        return ('建议报价 = 客户档位价 %s 元/份（固定档位，不按成本或市场价折算）；'
                '毛利率 =（报价 − %s 合计）÷ 报价' % (p['quote_fixed'], p['field']))
    mm = p.get('margin_min', 0.15)
    if p.get('quote_ratio') is None:
        return ('建议报价 = %s 合计 ÷ (1 − %s)，向上取整到 %s 元；毛利率 =（报价 − %s 合计）÷ 报价'
                '（2026-12-01 起默认成本加成保毛利，不再按市场价折价；单件倍率虚高时避免报价被市场价顶飞）'
                % (p['field'], mm, p['round_to'], p['field']))
    return ('建议报价 = max(市场价合计 × %s, %s 合计 ÷ (1 − %s))，向上取整到 %s 元；'
            '毛利率 =（报价 − %s 合计）÷ 报价（显式指定市场折价比例时，仍以保毛利为地板）'
            % (p['quote_ratio'], p['field'], mm, p['round_to'], p['field']))


def fallback_lines(combos):
    """「规则与校验」表里的降级放宽记录段（2026-12-11，独立新段落，不混进 changelog）。

    只在实际发生放宽（triggered 或有放宽套）时输出——无放宽不得出现该段
    （QC ⑳ 核查披露完整性）。逐级披露改了什么/前后值/补出几套，放宽套逐套
    点名 fallback_levels 标记；阶梯走完仍不足时附诊断。
    """
    fb = ((combos.get('meta') or {}).get('fallback_relax') or {})
    marked = fb.get('marked_sets') or []
    if not (fb.get('triggered') or marked):
        return []
    out = [('', False), ('降级放宽记录', True)]
    out.append(('· 机制：场景实出不足配额（含 0 套）时按阶梯 %s 逐级放宽、每级重新枚举、'
                '补齐即停；合计容差 %.0f%%。铁律边界不放宽：一场景一簇、套内不同性质族、'
                '套内品名唯一（跨套复用 L6 默认不在阶梯）、单件倍率 1.2~3.0、品牌白名单、'
                '售罄下架硬过滤；Σ市场价门槛维持原值不随放宽上浮。'
                % (' → '.join(fb.get('ladder') or []),
                   100.0 * float(fb.get('tolerance') or 0)), False))
    for t in (fb.get('trace') or []):
        gain = ('，补出 %d 套' % t['sets_gained']) if t.get('sets_gained') else ''
        out.append(('    · [%s] %s：%s（%s → %s）%s'
                    % (t.get('level') or '-', t.get('scene') or '-',
                       t.get('action') or '-',
                       json.dumps(t.get('before'), ensure_ascii=False, default=str),
                       json.dumps(t.get('after'), ensure_ascii=False, default=str),
                       gain), False))
    if marked:
        out.append(('· 由放宽补出的套（fallback_levels 逐套标记，QC ⑳ 逐套复算）：'
                    + '；'.join('%s（%s，级别 %s）'
                                % (m.get('no'), m.get('scene') or '-',
                                   '、'.join(m.get('levels') or []))
                                for m in marked), False))
    if fb.get('diagnosis'):
        out.append(('· [warn] %s' % fb['diagnosis'], False))
    return out


def staple_unit_lines(combos, rules):
    """固定口径 66 披露：粮油金额占比带 + 槽位单位成本上限。

    未配置则返回空列表，说明页不出现这两行（历史任务渲染零回归）。
    """
    def _f(v):
        try:
            return float(v)
        except (TypeError, ValueError):
            return None

    scns = (rules.get('category') or {}).get('scenarios') or []
    by_scn = {}
    for s in combos.get('sets') or []:
        by_scn.setdefault(str(s.get('scenario') or ''), []).append(s)
    _ST_NAT = {'大米', '面粉挂面', '杂粮玉米', '杂粮/玉米', '食用油', '粮油礼盒'}
    share_bits, unit_seen, unit_bits = [], [], []
    for sc in scns:
        name = str(sc.get('name') or '')
        so = sc.get('other') or {}
        lo, hi = _f(so.get('staple_share_min')), _f(so.get('staple_share_max'))
        clo, chi = _f(so.get('staple_count_min')), _f(so.get('staple_count_max'))
        if lo is not None or hi is not None or clo is not None or chi is not None:
            rng = (['金额≥%d%%' % round(lo * 100)] if lo is not None else []) + \
                  (['金额≤%d%%' % round(hi * 100)] if hi is not None else []) + \
                  (['件数≥%d%%' % round(clo * 100)] if clo is not None else []) + \
                  (['件数≤%d%%' % round(chi * 100)] if chi is not None else [])
            act = []
            for x in (by_scn.get(name) or []):
                its = x.get('items') or []
                n_st = sum(1 for it in its if str(it.get('nature') or '') in _ST_NAT)
                act.append('%s 金额%.1f%%、件数 %d/%d'
                           % (x.get('no'), (_f(x.get('staple_share')) or 0) * 100, n_st, len(its)))
            share_bits.append('%s %s（实测 %s）'
                              % (name, '、'.join(rng), '；'.join(act) or '本版未出套'))
        for sl in (sc.get('slots') or []):
            mx, mn = _f(sl.get('unit_price_max')), _f(sl.get('unit_price_min'))
            if mx is None and mn is None:
                continue
            unit = str(sl.get('unit_price_unit') or 'auto')
            unit = {'auto': '元/L 或 元/kg', 'L': '元/L', 'kg': '元/kg'}.get(unit, '元/%s' % unit)
            # 键里带场景名：两个场景的同名槽位（都叫「大米」）限额不同时必须分开写，
            # 否则会渲染成「大米 ≤8.5 元/kg、大米 ≥10 元/kg」自相矛盾。
            key = (name, str(sl.get('name') or ''), mn, mx, unit)
            if key in unit_seen:
                continue
            unit_seen.append(key)
            lim = (('≤%g ' % mx) if mx is not None else '') + (('≥%g ' % mn) if mn is not None else '')
            _prefix = ('%s·' % name) if len(scns) > 1 else ''
            unit_bits.append('%s%s %s%s' % (_prefix, sl.get('name') or '', lim.strip(), unit))
    out = []
    if share_bits:
        out.append(('· 粮油结构约束（固定口径 66）：%s。'
                    '口径＝大米/面粉杂粮/食用油这几类「粮+油」的合计；金额口径按 Σ%s 算占比，'
                    '件数口径按粮油件数 ÷ 本套件数。「实惠粮油为主」用件数口径（粮油单价低，'
                    '金额占比天然上不去），「品质粮油为主」用金额口径（钱花在粮油上才算品质）；'
                    '调味品、豆制品、酱菜不计入粮油，避免零食堆件数把占比冲高。'
                    % ('；'.join(share_bits), (rules.get('price') or {}).get('field', '代发价')),
                    False))
    if unit_bits:
        out.append(('· 单位成本上限（固定口径 66）：%s——按【规格】净含量/容量折算，'
                    '规格无法核算的款不入选。「实惠」比的是每升/每公斤花多少钱，'
                    '不是单件标价：同为 72 元，5L 桶装油合 14.6 元/L，1L×2 礼盒合 72 元/L。'
                    % '、'.join(unit_bits), False))
    return out


def proportion_lines(combos, rules=None):
    """固定口径 67 披露：结构配比模板（软参考）目标占比 vs 逐套实测贴合度。

    未启用模板（meta 无 proportion_template）返回空列表 → 说明页零回归。
    """
    pt = (combos.get('meta') or {}).get('proportion_template') or {}
    if not pt.get('active'):
        return []

    def _pct(xs):
        return '/'.join('%.0f%%' % (float(x) * 100) for x in (xs or []))

    bits = []
    for s in pt.get('sets') or []:
        if s.get('fit') is None:
            bits.append('%s %d件（与模板 %d 件不符，不参与）'
                        % (s.get('no'), int(s.get('n') or 0), int(pt.get('n') or 0)))
        else:
            bits.append('%s 贴合度%.2f（实测 %s）'
                        % (s.get('no'), float(s.get('fit')), _pct(s.get('shares'))))
    kind_txt = ('并重=各件平权、不指定主品' if pt.get('equal')
                else '主次/金字塔仅做排序参考、不指定主品')
    return [('· 结构配比模板（固定口径 67）：%s——目标占比 %s（口径=每件%s ÷ 本套Σ%s，降序比对）；'
             '软参考：只进排序加分（权重 %.2f）、不剪枝、不卡硬约束，%s。逐套实测：%s'
             % (pt.get('label') or pt.get('id') or '-', _pct(pt.get('shares')),
                pt.get('basis') or '代发价', pt.get('basis') or '代发价',
                float(pt.get('weight') or 0.0), kind_txt, '；'.join(bits) or '本版未出套'),
             False)]


def build_sheet3(wb, combos, rules, qc, snap=None, recs=None):
    ws = wb.create_sheet('规则与校验')
    ws.sheet_view.zoomScale = ZOOM
    ws.column_dimensions['A'].width = 4
    ws.column_dimensions['B'].width = 122
    p, c, o = rules['price'], rules['category'], rules['other']
    st = combos.get('stats', {})

    lines = [
        ('%s — 规则与校验' % rules['name'], SZ_TITLE, True),
        ('', SZ_BODY, False),
        ('一、数据源与价格口径', SZ_BODY, True),
        ('数据源：%s' % (rules.get('data_source_desc') or '甜卿价册（春节特刊 + 全年品价册）'), SZ_BODY, False),
    ]
    snap_txt = snapshot_line(snap)
    if snap_txt:
        lines.append((snap_txt, SZ_BODY, False))
    stale_txt = stale_line(snap)
    if stale_txt:
        lines.append((stale_txt, SZ_BODY, False))
    lines += [
        ('价格字段：Σ%s ∈ [%s, %s] 元（全局兜底，各场景可各自覆盖）；市场价合计 ÷ %s 合计 ≥ %s'
         '（价值感背书下限，低于此通常说明市场价虚标不足；个别套改用市场价为实数的品牌时会低于此线，'
         '属真实低价而非虚标，已在该套卖点栏注明实际倍率与报价折扣）'
         % (p['field'], p['sum_min'], p['sum_max'], p['field'], p['ratio_min']), SZ_BODY, False),
        (('市场价合计硬门槛：Σ市场价 ≥ %s 元' % p['market_sum_min'], SZ_BODY, False)
         if p.get('market_sum_min') else ('', SZ_BODY, False)),
        *[(t, SZ_BODY, b) for t, b in staple_unit_lines(combos, rules)],
        *[(t, SZ_BODY, b) for t, b in proportion_lines(combos, rules)],
        (_quote_rule_text(p), SZ_BODY, False),
    ]
    # 自定义口径说明（rules.notes，逐条成行）
    for _n in (rules.get('notes') or []):
        lines.append((str(_n), SZ_BODY, False))
    lines.append(('', SZ_BODY, False))
    # 与本版变更（skillopt4 2026-12-10，固定口径 46）：rules.changelog 逐条渲染进说明页，
    # 规则迭代时披露「这版相对上一版改了什么/为什么」；不配 changelog 就不出该段（向后兼容）。
    if rules.get('changelog'):
        lines.append(('与本版变更（相对上一版交付）', SZ_BODY, True))
        for _cl in rules['changelog']:
            lines.append(('· %s' % str(_cl), SZ_BODY, False))
        lines.append(('', SZ_BODY, False))
    lines += [(t, SZ_BODY, b) for t, b in scene_lines(combos, rules)]
    meta = combos.get('meta') or {}
    scope = meta.get('name_unique_scope') or 'run'
    scns = meta.get('scenarios') or []
    quota_txt = (('每场景方案上限：%s' % '、'.join(f"{x['name']} {x.get('max_sets', '-')} 套" for x in scns))
                 if meta.get('scene_mode') == 'multi' else
                 ('最多 %s 套方案' % o['max_sets']))
    # 同品牌跨套超限（品类独占造成的必要重复）：如实披露哪家、跨几套、以及两套取的是不同品类
    _bc = {}
    for _s in combos.get('sets') or []:
        for _it in _s.get('items') or []:
            for _b in [x.strip() for x in re.split(r'[/／]', str(_it.get('brand') or '')) if x.strip()]:
                _bc[_b] = _bc.get(_b, 0) + 1
    _over = {k: v for k, v in _bc.items() if v > int(o['brand_max_sets'])}
    over_txt = ''
    if _over:
        over_txt = ('。另：本版 %s 跨 %s 套——该品类在价册里只有这一家可选，两套分别取它的不同品类，'
                    '同一套内没有重复品牌，按「宁可选品受限也不空槽」处理'
                    % ('、'.join(k for k, _ in sorted(_over.items(), key=lambda x: -x[1])),
                       '、'.join(str(v) for _, v in sorted(_over.items(), key=lambda x: -x[1]))))
    lines += [
        ('', SZ_BODY, False),
        ('三、其他规则', SZ_BODY, True),
        ('品牌层级：%s；有产品图：%s；跨套单品唯一：%s（%s）；单品最多复用 %s 套；同品牌最多 %s 套；%s%s'
         % ('/'.join(t or '无评级' for t in o['brand_tier']), '是' if o['require_image'] else '否',
            '是' if o['item_max_reuse'] <= 1 else '否',
            '同一场景内' if scope == 'scenario' else '整份交付内',
            o['item_max_reuse'], o['brand_max_sets'], quota_txt, over_txt), SZ_BODY, False),
        ('优先品牌（加分项）：%s' % ('、'.join(o['priority_brands']) or '无'), SZ_BODY, False),
        ('选品不看链接：%s' % ('否——本次按 rules 要求筛了链接（非常规口径）'
                          if o.get('require_link') else
                          '是——礼品渠道，不要求链接、不核京东/淘宝有货，链接列仅照价册展示'),
         SZ_BODY, False),
        ('去重口径：套内品牌不重复（%s）；套内品名不重复（%s）；套内性质不重复（%s，按品名判，不只按大类）；'
         '%s品名不重复（%s，同品名不同规格也算重复）'
         % ('是' if o.get('brand_unique_in_set', True) else '否',
            '是' if o.get('name_unique_in_set', True) else '否',
            '是' if (meta.get('nature') or {}).get('enabled') else '否',
            '同一场景内' if scope == 'scenario' else '同一档位内',
            ('是，每品名最多出现 %s 套' % o.get('name_max_reuse', 1))
            if o.get('name_unique_across_sets', True) else '否'), SZ_BODY, False),
        ('', SZ_BODY, False),
    ]
    lines += [(t, SZ_BODY, b) for t, b in selection_lines(combos, rules, recs)]
    lines += [(t, SZ_BODY, b) for t, b in slot_cond_lines(combos)]
    lines += [(t, SZ_BODY, b) for t, b in season_lines(combos)]
    # 降级放宽记录（2026-12-11）：独立段落，只在实际放宽时出现（QC ⑳ 核查披露完整性）
    lines += [(t, SZ_BODY, b) for t, b in fallback_lines(combos)]
    lines += [
        ('', SZ_BODY, False),
        ('六、枚举与筛选结果', SZ_BODY, True),
        (('可用产品池 %s 款 → 本版为人工复核选品（先按规则枚举候选择优，再由人工按品类结构与品牌'
          '分散度定稿）→ 最终 %s 套' % (st.get('pool', '-'), len(combos['sets'])))
         if st.get('evaluated') in (None, '-', '') else
         ('可用产品池 %s 款 → 枚举候选组合 %s 个 → 过全部门槛 %s 个 → 最终入选 %s 套'
          % (st.get('pool', '-'), st.get('evaluated'), st.get('passed'), len(combos['sets']))), SZ_BODY, False),
        ('各门槛淘汰数：价格区间 %s、倍率不足 %s、品牌/单品重复 %s、同性质/同大类重复 %s、件数不符 %s'
         % (st.get('price_range', 0), st.get('ratio', 0), st.get('brand_dup', 0),
            (st.get('nature_dup') or 0) + (st.get('subcat_dup') or 0),
            st.get('item_count', 0)), SZ_BODY, False),
        ('', SZ_BODY, False),
        ('七、交付前质检', SZ_BODY, True),
    ]
    if qc:
        for line in qc.get('summary_lines', []):
            lines.append((line, SZ_BODY, False))
        lines.append(('质检结论：%s' % ('全部通过' if qc.get('pass') else '存在未通过项，禁止交付'),
                      SZ_BODY, True))
    else:
        lines.append(('（本次渲染未附带质检报告，请在生成后运行 qc_combo.py 复核）', SZ_BODY, False))
    lines += [
        ('', SZ_BODY, False),
        ('八、输出模板与使用说明', SZ_BODY, True),
        ('① 明细表按用户指定模板返回（assets/返回模板.xlsx，2026-11-24 起优先级最高）：'
         f'第 1 行就是表头 {len(COLS)} 列——A:W 为价册属性（序号…偏远不发货地区），'
         f'最右侧 {len(SUM_COLS)} 列为合计（'
         + ' / '.join(h.replace('\n', '') for h in SUM_COLS)
         + f'），按本单价格字段「{(rules.get("price") or {}).get("field", "代发价")}」取值；'
         + ('全部方案合在同一张「方案明细」工作表（2026-12-02 按用户要求合并），按单品礼盒→双件→三件'
            '顺序连续编号，与「组合方案总表」逐套对应。'
            if (rules.get('other') or {}).get('single_detail_sheet') else '一个档位一张工作表，')
         + f'表内每个方案占一个纵向块，块首序号纵向合并、{len(SUM_COLS)} 列合计纵向合并黄底；'
         '表头与正文统一微软雅黑 12 号。', SZ_BODY, False),
        ('② 本表价格均取自价册（特刊/全年册）原值，未做任何估算或回填；"京东/顺丰代发价"栏保留价册原文，'
         '写"按实际运费收取"等说明文字的不进合计（合计只累加数值单元格）。', SZ_BODY, False),
        (('③ 产品图片为 WPS 单元格内嵌图（DISPIMG），保留价册原图字节、等比缩放显示，未压缩重采样；'
          '用 Excel 打开请改用"Excel兼容版"文件。')
         if (rules.get('other') or {}).get('excel_compat_copy', False) else
         ('③ 产品图片为 WPS 单元格内嵌图（DISPIMG），保留原图字节；本单未生成 Excel 兼容版，'
          '微软 Excel 打开可能不显示图片，需要时可在 rules.other.excel_compat_copy 写 true 重生成。'),
         SZ_BODY, False),
        (('④ 链接：本单按要求只保留有京东链接、且京东自营在售的款（临时口径，见第四段）；'
          '明细表链接列照价册原文给出，可直接点开核价。')
         if (rules.get('other') or {}).get('require_link') else
         ('④ 链接沿用价册原文，仅作参考展示：本品为礼品渠道，选品不看链接，也不核验京东/淘宝等公域平台'
          '是否有货；若某次要按链接筛品，属临时口径，会在「规则与校验」第四段注明。'), SZ_BODY, False),
        ('⑤ 单元格里写「/」= 价册原表该项为空，不代表 0 或免费；「不代发 / 待更新」这类原文保留，'
         '属价册记录的真实状态。', SZ_BODY, False),
    ]
    for i, (txt, sz, bold) in enumerate(lines, 1):
        cell = ws.cell(row=i, column=2, value=txt)
        cell.font = Font(name=FONT, size=sz, bold=bold,
                         color='FF1F6F3F' if bold and sz >= 14 else ('FF1F6F3F' if bold else 'FF404040'))
        cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=False)
    ws.sheet_view.showGridLines = False


def build_compat(path, combos, recs, images, field='代发价', quote_ratio=None, single=False):
    wb = Workbook()
    wb.remove(wb.active)
    wb.calculation.fullCalcOnLoad = True     # 合计是公式，打开就重算，别等用户按 F9
    bufs = []
    for nm, cbs in group_by_tier(combos, single):
        _, b = build_tier_sheet(wb, nm, cbs, recs, images, compat=True)
        bufs += b
    build_sum_sheet(wb, combos, quote_ratio, field)
    wb.save(path)
    del bufs


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--pool', required=True)
    ap.add_argument('--combos', required=True)
    ap.add_argument('--images', required=True)
    ap.add_argument('--sources', required=True)
    ap.add_argument('--rules', required=True)
    ap.add_argument('--out', required=True)
    ap.add_argument('--qc-report', default='')
    ap.add_argument('--snapshot', default='',
                    help='数据源快照信息（sources_snapshot.json），写入「规则与校验」表')
    ap.add_argument('--pics', default='build/pics_origin,build/pics_clean,build/pics',
                    help='本地导图目录（逗号分隔，按顺序命中）：文件名 = DISPIMG ID。'
                         'kdocs 导出的 xlsx 不含图片实体，必须靠这条路补图。'
                         '先跑 plan_cellpics.py + grab_cellpics.js + clean_cellpics.py')
    args = ap.parse_args()

    recs = {json.loads(l)['_pid']: json.loads(l) for l in open(args.pool, encoding='utf-8')}
    combos = json.loads(Path(args.combos).read_text(encoding='utf-8'))
    img_idx = json.loads(Path(args.images).read_text(encoding='utf-8'))
    sources = json.loads(Path(args.sources).read_text(encoding='utf-8'))
    rules = json.loads(Path(args.rules).read_text(encoding='utf-8'))
    global ROW_MODE
    ROW_MODE = str((rules.get('other') or {}).get('row_height') or 'template').lower()
    single_detail = bool((rules.get('other') or {}).get('single_detail_sheet'))
    rules.setdefault('price', {}).setdefault('quote_ratio', None)
    rules['price'].setdefault('margin_min', 0.15)
    rules['price'].setdefault('sum_min', 0)
    rules['price'].setdefault('sum_max', 0)
    rules['price'].setdefault('ratio_min', 0)
    rules['price'].setdefault('field', '代发价')
    # 2026-12-06 用户口径：最右侧合计列按方案价格字段只保留「价格列 + 市场价」两列
    configure_sum(rules['price']['field'])
    rules['price'].setdefault('round_to', 5)
    rules.setdefault('category', {}).setdefault('slots', [])
    rules['category'].setdefault('exclude', [])
    rules['category'].setdefault('unique_subcat', True)
    rules['category'].setdefault('unique_nature', True)
    rules.setdefault('other', {})
    for k, v in (('brand_tier', ['S', 'A']), ('require_image', True), ('item_max_reuse', 1),
                 ('brand_max_sets', 2), ('max_sets', 8), ('priority_brands', [])):
        rules['other'].setdefault(k, v)
    qc = json.loads(Path(args.qc_report).read_text(encoding='utf-8')) if args.qc_report else None
    snap = json.loads(Path(args.snapshot).read_text(encoding='utf-8')) if args.snapshot else None

    pids = [it['pid'] for cb in combos['sets'] for it in cb['items']]
    pics_dirs = [x.strip() for x in (args.pics or '').split(',') if x.strip()]
    images = extract_images(list(dict.fromkeys(pids)), recs, img_idx, sources, pics_dirs)
    print(f'图片 {len(images)} / {len(set(pids))}（明细 {len(pids)} 行）')

    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp = out.with_name(out.stem + '_tmp.xlsx')

    wb = Workbook()
    wb.remove(wb.active)
    wb.calculation.fullCalcOnLoad = True     # 合计是公式，打开就重算（WPS/Excel 都认）
    groups = group_by_tier(combos['sets'], single_detail)
    for nm, cbs in groups:
        build_tier_sheet(wb, nm, cbs, recs, images)
    build_sum_sheet(wb, combos['sets'], rules['price']['quote_ratio'], rules['price']['field'])
    build_sheet3(wb, combos, rules, qc, snap, recs)
    wb.save(tmp)
    inject(tmp, out, images)

    # Excel 兼容版（锚定图片，原始字节不重采样）—— 默认不生成，仅开关打开时产出
    excel_compat = bool((rules.get('other') or {}).get('excel_compat_copy', False))
    if excel_compat:
        build_compat(out.with_name(out.stem + '（Excel兼容版）.xlsx'), combos['sets'], recs, images,
                     rules['price']['field'], rules['price']['quote_ratio'], single_detail)
    print('工作表：%s' % ' / '.join(nm for nm, _ in groups) + ' / 组合方案总表 / 规则与校验')
    print(f'主文件 {out.name} ({out.stat().st_size / 1048576:.1f} MB)')
    if excel_compat:
        print(f'兼容版 {out.stem}（Excel兼容版）.xlsx')
    else:
        print('本次仅交付 WPS 内嵌图主文件（未生成 Excel 兼容版；'
              '如需 Excel 版在 rules.other 写 excel_compat_copy: true）')


if __name__ == '__main__':
    sys.exit(main())
