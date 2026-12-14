# -*- coding: utf-8 -*-
"""产品属性表 → 标准化产品池（products.jsonl + images_index.json）

价册 xlsx 通常 500MB~1.2GB，内含 WPS DISPIMG 内嵌图。用 zip + iterparse 流式解析，
内存占用恒定；不把整表读进上下文。

用法：
    python extract_pool.py --src A=春节特刊.xlsx --src B=全年品价册.xlsx \
        --out build/ [--rating 评级表.xlsx | --rating ""] [--limit-rows 3000]
    评级表默认取 assets/selection.json 的 brands.rating_file（assets/brand_rating.xlsx，
    双轨版品牌等级表）；传 --rating "" 显式关闭，传路径则本次覆盖。

价格显示值口径（2026-12-10 固化，固定口径 41）：
    四个价格列（I 集采 / J 代发 / K 京顺 / L 市场）取「金山文档/WPS 单元格显示值」——
    即单元格原值按自身 number_format 用 ROUND_HALF_UP 四舍五入后的金额。纯 XML 解析
    xl/styles.xml（numFmts + cellXfs），不引入 openpyxl，保持无依赖/恒定内存。
    只对 parse_price 返回 kind=='num' 的数值格式化；公式列以 <v> 缓存值为基准格式化。
    发生格式化变化时写 `_raw_<字段>`（原始浮点）与 `_fmt_<字段>`（小数位），供 QC 回源核对；
    无变化则不写。其余数值列（税率/箱规/序号等）一律不动。

产物（--out 目录）：
    products.jsonl      每行一个 SKU，含 _pid/_src/_sheet/_row/_brand_tier
    images_index.json   "A|ID_xxx" -> "xl/media/imageN.png"
    sources.json        {"A": "绝对路径", ...} 供渲染阶段回读图片
    extract_stats.json  统计
"""
import argparse
import json
import re
import sys
import zipfile
from pathlib import Path
from decimal import Decimal, ROUND_HALF_UP
import xml.etree.ElementTree as ET

M = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
DRAW = '{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}'

NUM_RE = re.compile(r'[-+]?\d+(?:\.\d+)?')
DISP_RE = re.compile(r'DISPIMG\("([^"]+)"')
EMPTY_PRICE = ('待更新', '不代发', '只集采', '仅集采', '无', '/', '')

# 标准 24 列位置映射（价册通用布局）
STD_COLS = {'A': '序号', 'B': '品牌', 'C': '品名', 'D': '内配', 'E': '规格', 'F': '条形码',
            'G': '箱规', 'H': '保质期', 'I': '集采价', 'J': '代发价', 'K': '京顺代发价',
            'L': '市场价', 'M': '产品图片', 'N': '链接', 'O': '备注', 'P': '产地', 'Q': '大类',
            'R': '税收编码', 'S': '税率', 'T': '产品尺寸', 'U': '发货地', 'V': '快递',
            'W': '偏远不发货地区'}

# ---- 价格严格解析 ----------------------------------------------------------
# 价格列混着说明文字（「按实际运费收取」「京东顺丰运费实收无折扣」「待更新」）。
# 这类单元格没有确定金额：绝不从文字里抠数字，更不能用 J 列回填 K 列。
NOPRICE_WORDS = ('运费', '实收', '按实', '按照实', '无折扣', '单独核算', '集采', '不代发',
                 '起代发', '起订', '起配', '待更新', '待定', '待上架', '一单一议')
NUM_FULL = re.compile(r'^[¥￥]?\s*(\d+(?:\.\d+)?)\s*元?$')
RE_SF = re.compile(r'顺丰\s*[¥￥]?\s*(\d+(?:\.\d+)?)')
RE_JD = re.compile(r'京东\s*[¥￥]?\s*(\d+(?:\.\d+)?)')


def parse_price(raw):
    """严格解析价格单元格 -> (value|None, kind)。kind: num/sf/jd/dual/empty/text/url"""
    if raw is None:
        return None, 'empty'
    s = str(raw).strip()
    if not s:
        return None, 'empty'
    if s.startswith('http'):
        return None, 'url'
    m = NUM_FULL.match(s)
    if m:
        return float(m.group(1)), 'num'
    if any(w in s for w in NOPRICE_WORDS):
        return None, 'text'
    sf, jd = RE_SF.search(s), RE_JD.search(s)
    if sf and jd:
        return min(float(sf.group(1)), float(jd.group(1))), 'dual'
    if sf:
        return float(sf.group(1)), 'sf'
    if jd:
        return float(jd.group(1)), 'jd'
    return None, 'text'


def norm_text(raw):
    return '' if raw is None else str(raw).strip()


def norm_brand(b):
    return re.sub(r'\s+', '', str(b or ''))


def name_key(n):
    s = re.sub(r'[\s\u3000]+', '', str(n or ''))
    s = re.sub(r'[（）()【】\[\]·\-—_/、，,。.*×xX＊]+', '', s)
    return s.lower()


def col_letters(ref):
    return re.match(r'[A-Z]+', ref).group()


# ---- 价格显示值：纯 XML 解析 styles.xml（无 openpyxl） --------------------
# 金山/WPS 单元格显示值 = 原值按 number_format 四舍五入。这里只读样式表，
# 建立「cellXfs 下标 -> 小数位数」映射；价格列命中 num 时据此格式化。
_BUILTIN_FMT = {
    '0': 'General', '1': '0', '2': '0.00', '3': '#,##0', '4': '#,##0.00',
    '9': '0%', '10': '0.00%', '14': 'mm-dd-yy', '49': '@',
}


def fmt_decimals(format_code):
    """number_format -> 显示小数位。General/'@'/空 -> None（原值不格式化）。

    0.0/0.00/#,##0.00 -> 1/2/2；整数格式（0 / 0_ / #,##0 / 千分位）-> 0；
    括号负数（会计式 0_);(0) / 0.00_);(0.00)）-> 按正数段小数位（无则 0，带 .00 则 2）。
    """
    nf = str(format_code or '')
    if 'General' in nf or nf in ('', '@'):
        return None
    m = re.search(r'0\.(0+)', nf)          # 0.00 / 0.0 / #,##0.00
    if m:
        return len(m.group(1))
    return 0                                # 0 / 0_ / #,##0 / 括号负数整数式


def load_style_decimals(z):
    """读 xl/styles.xml -> {cellXfs 下标: 小数位或 None}。纯 ET，无第三方依赖。"""
    if 'xl/styles.xml' not in z.namelist():
        return {}
    try:
        root = ET.fromstring(z.read('xl/styles.xml'))
    except Exception:  # noqa: BLE001
        return {}
    custom = {}
    nf_root = root.find(M + 'numFmts')
    if nf_root is not None:
        for e in nf_root.findall(M + 'numFmt'):
            custom[e.get('numFmtId')] = e.get('formatCode')
    out = {}
    cx = root.find(M + 'cellXfs')
    if cx is None:
        return out
    for idx, xf in enumerate(cx.findall(M + 'xf')):
        fid = xf.get('numFmtId') or '0'
        code = custom.get(fid, _BUILTIN_FMT.get(fid, 'General'))
        out[idx] = fmt_decimals(code)
    return out


def format_display(value, decimals):
    """按小数位用 ROUND_HALF_UP 格式化；decimals=None 或值非数值 -> 原值。

    禁用 python 内置 round()（银行家舍入），统一 Decimal(str(v)).quantize(..., ROUND_HALF_UP)。
    """
    if value is None or decimals is None:
        return value
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return value
    try:
        return float(Decimal(str(value)).quantize(Decimal(1).scaleb(-decimals),
                                                  rounding=ROUND_HALF_UP))
    except Exception:  # noqa: BLE001
        return value


def parse_shared(z):
    if 'xl/sharedStrings.xml' not in z.namelist():
        return []
    root = ET.fromstring(z.read('xl/sharedStrings.xml'))
    return [''.join(t.text or '' for t in si.iter(M + 't')) for si in root.findall(M + 'si')]


def sheet_map(z):
    rels = {}
    for rel in ET.fromstring(z.read('xl/_rels/workbook.xml.rels')):
        tgt = rel.get('Target')
        if tgt.startswith('/'):
            tgt = tgt[1:]
        elif not tgt.startswith('xl/'):
            tgt = 'xl/' + tgt
        rels[rel.get('Id')] = tgt
    out = []
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    for s in wb.iter(M + 'sheet'):
        out.append((s.get('name'), rels.get(s.get(R + 'id'), ''), s.get('state') or 'visible'))
    return out


def iter_rows(z, ss, sheet_path, max_rows=30000, style_dec=None):
    """流式读行。默认 yield (ri, d) 二元组（向后兼容所有旧调用方）。

    style_dec 传 styles.xml 解析出的 {cellXfs 下标: 小数位} 时，改 yield
    (ri, d, sty) 三元组，sty[col] = 该单元格 number_format 的小数位（None=原值）。
    仅价格列消费 sty，其余列不变。
    """
    empty_run = 0
    with z.open(sheet_path) as fh:
        for _, el in ET.iterparse(fh, events=('end',)):
            if el.tag != M + 'row':
                continue
            d, sty = {}, {}
            for c in el.findall(M + 'c'):
                col = col_letters(c.get('r'))
                t = c.get('t')
                v, isel = c.find(M + 'v'), c.find(M + 'is')
                val = None
                if t == 's' and v is not None:
                    val = ss[int(v.text)]
                elif t == 'inlineStr' and isel is not None:
                    val = ''.join(x.text or '' for x in isel.iter(M + 't'))
                elif v is not None:
                    val = v.text
                f = c.find(M + 'f')
                ftxt = f.text if (f is not None and f.text) else None
                if val is not None or ftxt:
                    d[col] = (val if val is not None else '', ftxt)
                    if style_dec is not None and c.get('s') is not None:
                        try:
                            sty[col] = style_dec.get(int(c.get('s')))
                        except (TypeError, ValueError):
                            sty[col] = None
            if style_dec is not None:
                yield int(el.get('r')), d, sty
            else:
                yield int(el.get('r')), d
            if not d:
                empty_run += 1
                if empty_run > 80:
                    break
            else:
                empty_run = 0
            el.clear()


def parse_images_index(z):
    """DISPIMG_ID -> media path"""
    idx = {}
    names = z.namelist()
    if 'xl/cellimages.xml' not in names:
        return idx
    try:
        rels = {}
        if 'xl/_rels/cellimages.xml.rels' in names:
            for rel in ET.fromstring(z.read('xl/_rels/cellimages.xml.rels')):
                tgt = rel.get('Target').replace('../', 'xl/').lstrip('/')
                if not tgt.startswith('xl/'):
                    tgt = 'xl/' + tgt
                rels[rel.get('Id')] = tgt
        root = ET.fromstring(z.read('xl/cellimages.xml'))
        for pic in root.iter(DRAW + 'pic'):
            nv = pic.find('.//' + DRAW + 'cNvPr')
            blip = pic.find('.//{http://schemas.openxmlformats.org/drawingml/2006/main}blip')
            if nv is not None and blip is not None:
                rid = blip.get(R + 'embed')
                if rid in rels:
                    idx[nv.get('name')] = rels[rid]
    except Exception as e:  # noqa: BLE001
        print(f'  [warn] cellimages 解析失败: {e}')
    return idx


def detect_header(d):
    vals = [str(v[0]).strip() for v in d.values() if v and v[0]]
    return any(v in ('品名', '商品名称', '产品名称') for v in vals) or '品牌' in vals


PRICE_STYLE_COLS = (('集采价', 'I'), ('代发价', 'J'), ('京顺代发价', 'K'), ('市场价', 'L'))


def extract_standard_sheet(z, ss, path, style_dec=None):
    rows, header_found = [], False
    for ri, d, sty in iter_rows(z, ss, path, style_dec={} if style_dec is None else style_dec):
        if not header_found:
            if detect_header(d):
                header_found = True
            continue
        c_val = norm_text(d.get('C', ('', None))[0])
        if not c_val or c_val in ('品名', '商品名称', '产品名称'):
            continue
        rec = {}
        for col, field in STD_COLS.items():
            v = d.get(col)
            if v is None:
                rec[field] = None
            else:
                val, f = v
                if field == '产品图片':
                    rec[field] = None
                    if f:
                        m = DISP_RE.search(f)
                        if m:
                            rec[field] = m.group(1)
                else:
                    rec[field] = norm_text(val)
        # 价格四列各自 number_format 的小数位（None=General/原值），供显示值格式化。
        for field, col in PRICE_STYLE_COLS:
            rec['_fmt_' + field] = sty.get(col)
        if rec.get('品名'):
            rows.append((ri, rec))
    return rows


def extract_baiguoyuan(z, ss, path, style_dec=None):
    """百果园特殊布局：A=礼包SKU D=图 F=明细 I=代发 J=零售 K=链接 L=备注 O=大类"""
    rows, cur = [], None
    for ri, d, sty in iter_rows(z, ss, path, style_dec={} if style_dec is None else style_dec):
        a = norm_text(d.get('A', ('', None))[0])
        if a and a != '商品名称':
            if cur:
                rows.append(cur)
            img = None
            df = d.get('D', ('', None))
            if df and df[1]:
                m = DISP_RE.search(df[1])
                if m:
                    img = m.group(1)
            cur = {
                '序号': None, '品牌': '百果园', '品名': a, '内配': '',
                '规格': norm_text(d.get('H', ('', None))[0]), '条形码': '', '箱规': '', '保质期': '',
                '集采价': None,
                '代发价': parse_price(d.get('I', (None, None))[0])[0],
                '京顺代发价': parse_price(d.get('I', (None, None))[0])[0],
                '市场价': parse_price(d.get('J', (None, None))[0])[0],
                '产品图片': img, '链接': norm_text(d.get('K', ('', None))[0]),
                '备注': norm_text(d.get('L', ('', None))[0]),
                '产地': norm_text(d.get('G', ('', None))[0]),
                '大类': norm_text(d.get('O', ('', None))[0]),
                '税收编码': norm_text(d.get('P', (None, None))[0]),
                '税率': parse_price(d.get('Q', (None, None))[0])[0],
                '产品尺寸': '', '发货地': '', '快递': '',
                '偏远不发货地区': norm_text(d.get('M', ('', None))[0]),
            }
            # 价格显示值：百果园 I=代发/京顺、J=市场（与标准布局 I/J/K/L 不同，按实际来源列取）
            cur['_fmt_集采价'] = None
            cur['_fmt_代发价'] = sty.get('I')
            cur['_fmt_京顺代发价'] = sty.get('I')
            cur['_fmt_市场价'] = sty.get('J')
        elif cur is not None:
            f = norm_text(d.get('F', ('', None))[0])
            if f:
                cur['内配'] = (cur['内配'] + '\n' + f).strip()
    if cur:
        rows.append(cur)
    return [(i + 3, r) for i, r in enumerate(rows)]


RATING_HEADERS = ('知名度等级', '品牌等级', '品牌评级', '等级', '评级')
SKILL_ROOT = Path(__file__).resolve().parent.parent


def default_rating_path(tag=''):
    """默认评级表：先按册取 brands.rating_by_src[tag]，没有就用 brands.rating_file。"""
    try:
        cfg = json.loads((SKILL_ROOT / 'assets' / 'selection.json').read_text(encoding='utf-8'))
        brands = cfg.get('brands') or {}
        rel = str((brands.get('rating_by_src') or {}).get(tag) or '').strip() if tag else ''
        if not rel:
            rel = str(brands.get('rating_file') or '').strip()
        if not rel:
            return ''
        p = Path(rel)
        if not p.is_absolute():
            p = SKILL_ROOT / p
        return str(p) if p.exists() else ''
    except Exception:  # noqa: BLE001
        return ''


def parse_rating(path):
    """评级表 -> {brand: tier}。

    兼容两种版式：
    ① 旧版：A 列 = S/A/B，B 列 = 品牌；
    ② 双轨版（assets/brand_rating.xlsx）：自动定位表头「品牌」+「知名度等级」等，
       按表头列取值；「说明」页没有品牌列会被跳过。
    """
    tiers = {}
    if not path or not Path(path).exists():
        return tiers
    z = zipfile.ZipFile(path)
    ss = parse_shared(z)
    for sname, spath, state in sheet_map(z):
        if state != 'visible' or not spath.endswith('.xml'):
            continue
        try:
            rows = iter_rows(z, ss, spath)
            brand_col, tier_col = '', ''
            for _ri, d in rows:
                head = {norm_text(v[0]): k for k, v in d.items() if norm_text(v[0])}
                if '品牌' in head:
                    for h in RATING_HEADERS:
                        if h in head:
                            brand_col, tier_col = head['品牌'], head[h]
                            break
                    if tier_col:
                        break
            if not brand_col:
                brand_col, tier_col = 'B', 'A'
            for _ri, d in rows:
                brand = norm_text(d.get(brand_col, ('', None))[0])
                tier = norm_text(d.get(tier_col, ('', None))[0]).upper()[:1]
                if tier in ('S', 'A', 'B', 'C') and brand and brand != '品牌':
                    tiers[norm_brand(brand)] = tier
        except Exception:  # noqa: BLE001
            continue
    z.close()
    return tiers


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--src', action='append', default=[], metavar='TAG=PATH',
                    help='价册文件，TAG 建议 A=主源(春节特刊) B=辅源(全年册)，可重复')
    ap.add_argument('--out', required=True, help='输出目录')
    ap.add_argument('--rating', default=None, help='品牌评级表 xlsx；默认自动取 selection.json 的 brands.rating_file，传空串 "" 可关闭')
    ap.add_argument('--images-from', action='append', default=[], metavar='TAG=PATH',
                    help='只从这个文件取图片索引（用于「数据用导出件、图片用原始件」：'
                         '原始件有 xl/media 真原图，导出件没有）')
    ap.add_argument('--limit-rows', type=int, default=0, help='调试用：每表最多解析行数')
    args = ap.parse_args()

    if not args.src:
        ap.error('至少需要一个 --src TAG=PATH')

    sources = {}
    for spec in args.src:
        if '=' not in spec:
            ap.error(f'--src 需要 TAG=PATH 格式: {spec}')
        tag, p = spec.split('=', 1)
        p = Path(p.strip('"'))
        if not p.exists():
            ap.error(f'文件不存在: {p}')
        sources[tag.strip()] = str(p.resolve())

    out_dir = Path(args.out)
    out_dir.mkdir(parents=True, exist_ok=True)

    only_tag = next(iter(sources)) if len(sources) == 1 else ''
    rating = default_rating_path(only_tag) if args.rating is None else args.rating
    print('== 解析品牌评级表 ==', rating or '（未启用）', '（按册自动选择；多册任务用全局默认表）')
    tiers = parse_rating(rating)
    print(f'  评级 {len(tiers)} 条（S={sum(1 for v in tiers.values() if v == "S")}, '
          f'A={sum(1 for v in tiers.values() if v == "A")}, '
          f'B={sum(1 for v in tiers.values() if v == "B")}）')

    all_products, img_index = {}, {}
    stats = {'files': [], 'total_rows': 0, 'skipped_no_price': 0}

    for tag, fpath in sources.items():
        print(f'== 解析 [{tag}] {Path(fpath).name} ==')
        z = zipfile.ZipFile(fpath)
        ss = parse_shared(z)
        idx = parse_images_index(z)
        style_dec = load_style_decimals(z)   # 价格显示值：cellXfs 下标 -> 小数位
        for k, v in idx.items():
            img_index[f'{tag}|{k}'] = v
        print(f'  sharedStrings={len(ss)}, cellimages={len(idx)}, styles={len(style_dec)}')

        for sname, spath, state in sheet_map(z):
            if state != 'visible' or not spath.endswith('.xml') or 'worksheets' not in spath:
                continue
            if sname == '产品目录':
                continue
            try:
                if '百果园' in sname:
                    rows = extract_baiguoyuan(z, ss, spath, style_dec)
                else:
                    rows = extract_standard_sheet(z, ss, spath, style_dec)
            except Exception as e:  # noqa: BLE001
                print(f'  [ERROR] {sname}: {e}')
                continue
            if args.limit_rows:
                rows = rows[:args.limit_rows]
            kept = 0
            for ri, rec in rows:
                stats['total_rows'] += 1
                rec['_src'] = tag
                rec['_sheet'] = sname
                rec['_row'] = ri
                for pf in ('集采价', '代发价', '京顺代发价', '市场价'):
                    raw = rec.get(pf)
                    v, kind = parse_price(raw)
                    if pf == '京顺代发价':
                        rec['_k_raw'] = '' if raw is None else str(raw).strip()
                        rec['_k_kind'] = kind
                        rec['_k_ok'] = v is not None
                    elif pf == '代发价':
                        rec['_j_raw'] = '' if raw is None else str(raw).strip()
                    # 价格显示值：仅 num 按 number_format 用 ROUND_HALF_UP 格式化；
                    # 公式列以 <v> 缓存值（已由 parse_price 读出）为基准。变化时留 _raw_/_fmt_。
                    dec = rec.pop('_fmt_' + pf, None)
                    if kind == 'num' and v is not None and dec is not None:
                        disp = format_display(v, dec)
                        if isinstance(disp, (int, float)) and abs(disp - v) > 1e-12:
                            rec['_raw_' + pf] = v
                            rec['_fmt_' + pf] = dec
                            stats['display_changed'] = stats.get('display_changed', 0) + 1
                            v = disp
                    rec[pf] = v
                rec['品牌'] = norm_brand(rec.get('品牌')) or sname.replace('（入仓）', '').replace('(入仓)', '')
                rec['_brand_tier'] = tiers.get(norm_brand(rec['品牌']), '')
                if rec['代发价'] is None and rec['市场价'] is None and rec['集采价'] is None:
                    stats['skipped_no_price'] += 1
                    continue
                key = (norm_brand(rec['品牌']), name_key(rec['品名']),
                       re.sub(r'\s+', '', rec.get('规格') or ''))
                old = all_products.get(key)
                if old is None:
                    all_products[key] = rec
                    kept += 1
                else:
                    changed = False
                    for f2, v2 in rec.items():
                        if f2.startswith('_'):
                            continue
                        if old.get(f2) in (None, '', []) and v2 not in (None, '', []):
                            old[f2] = v2
                            changed = True
                    if changed and old['_src'] != tag:
                        old['_src'] = old['_src'] + '+' + tag
            stats['files'].append({'tag': tag, 'sheet': sname, 'rows': len(rows), 'kept': kept})
            print(f'  {sname}: {len(rows)} 行')
        z.close()

    # 跨册补值：某册 K 列写「待更新」，另一册同款有数值 → 合并吸收了数值，元数据同步
    n_patch = 0
    for rec in all_products.values():
        if rec.get('京顺代发价') is not None and rec.get('_k_kind') in ('text', 'empty', 'url'):
            rec['_k_raw_orig'] = rec.get('_k_raw')
            rec['_k_raw'] = f"{rec['京顺代发价']:g}"
            rec['_k_kind'] = 'num'
            rec['_k_ok'] = True
            rec['_k_note'] = '跨册补值：该册代发价栏无价，取另一册同款数值'
            n_patch += 1
    if n_patch:
        print(f'  跨册补值对齐 {n_patch} 条')

    # 图片索引可以单独指定来源：数据用导出件（快、稳），图片用原始件（有 xl/media 真原图）
    for spec in args.images_from:
        if '=' not in spec:
            ap.error(f'--images-from 需要 TAG=PATH 格式: {spec}')
        tag, p = spec.split('=', 1)
        tag, p = tag.strip(), Path(p.strip('"'))
        if not p.exists():
            print(f'  [warn] --images-from 文件不存在，忽略：{p}')
            continue
        try:
            with zipfile.ZipFile(p) as zi:
                iidx = parse_images_index(zi)
        except Exception as e:  # noqa: BLE001
            print(f'  [warn] --images-from 解析失败（{e}），用它当数据源会没有图')
            iidx = {}
        if iidx:
            for k in [k for k in img_index if k.startswith(f'{tag}|')]:
                del img_index[k]
            for k, v in iidx.items():
                img_index[f'{tag}|{k}'] = v
            print(f'  [图片] {tag} 改用原始件 {p.name}：cellimages {len(iidx)} 条（真原图，非缩略图）')
        else:
            print(f'  [图片] {p.name} 里没有 cellimages（不是原始件），该 tag 仍用原数据源的图片索引')

    # P#### 只是给人看的展示序号，绝不能当目录 join key（在线价册一插行就漂移）。
    # 真正的身份是 _sku_key = 品牌+品名+规格+内配 的内容哈希，与扫描顺序无关。
    import sku_identity
    prev_by_sku, prev_identity = {}, {}
    prev_file = out_dir / 'products.jsonl'
    if prev_file.exists():
        for line in open(prev_file, encoding='utf-8'):
            try:
                o = json.loads(line)
            except Exception:  # noqa: BLE001
                continue
            sku = o.get('_sku_key') or sku_identity.sku_key(o)
            pid = o.get('_pid')
            if pid and sku and sku not in prev_by_sku:
                prev_by_sku[sku] = pid
                prev_identity[sku] = sku_identity.identity(o)
    used, counter = set(prev_by_sku.values()), [0]
    pid_stats = {'reused': 0, 'identity_conflict': 0, 'new': 0}

    def alloc_pid(rec):
        sku = rec['_sku_key']
        old_pid = prev_by_sku.get(sku)
        if old_pid:
            # 内容哈希相同还要再核对原文，防旧池被人手工改过字段后又误复用。
            if sku_identity.same_identity(rec, prev_identity[sku]):
                pid_stats['reused'] += 1
                return old_pid
            pid_stats['identity_conflict'] += 1
        while True:
            pid = f'P{counter[0]:04d}'
            counter[0] += 1
            if pid not in used:
                used.add(pid)
                pid_stats['new'] += 1
                return pid

    # 身份四字段可能被价册录成两行（如 350ML / 350ml、不同图片 ID）。
    # 对这种真重复组加确定性后缀，保证每件商品仍有唯一稳定键；后缀不含来源行号。
    import hashlib
    import collections
    by_sku = collections.defaultdict(list)
    for rec in all_products.values():
        rec['_sku_key'] = sku_identity.sku_key(rec)
        by_sku[rec['_sku_key']].append(rec)
    tie_broken = 0
    for sku, group in by_sku.items():
        if len(group) < 2:
            continue
        for rec in group:
            raw = '\x1f'.join(str(rec.get(f) or '') for f in (
                '品牌', '品名', '规格', '内配', '条形码', '产品图片', '_src', '_sheet'))
            rec['_sku_key'] = sku + '-' + hashlib.sha1(raw.encode('utf-8')).hexdigest()[:4]
            tie_broken += 1
    if tie_broken:
        print(f'  身份并列 {tie_broken} 行已按原文/条码/图片 ID 加确定性后缀（未用来源行号）')

    pid_identity = {}
    with open(out_dir / 'products.jsonl', 'w', encoding='utf-8') as fh:
        for k, rec in all_products.items():
            rec['_identity'] = sku_identity.identity(rec)
            rec['_pid'] = alloc_pid(rec)
            pid_identity[rec['_pid']] = {
                'sku_key': rec['_sku_key'], 'identity': rec['_identity'],
                'brand': rec.get('品牌'), 'name': rec.get('品名'),
                'spec': rec.get('规格'), 'inner': rec.get('内配'),
            }
            fh.write(json.dumps(rec, ensure_ascii=False) + '\n')
    (out_dir / 'pid_identity.json').write_text(
        json.dumps(pid_identity, ensure_ascii=False, indent=1), encoding='utf-8')

    (out_dir / 'images_index.json').write_text(
        json.dumps(img_index, ensure_ascii=False, indent=1), encoding='utf-8')
    (out_dir / 'sources.json').write_text(
        json.dumps(sources, ensure_ascii=False, indent=1), encoding='utf-8')

    have_img = sum(1 for r in all_products.values() if r.get('产品图片'))
    have_k = sum(1 for r in all_products.values() if r.get('代发价') is not None)
    have_c = sum(1 for r in all_products.values() if r.get('集采价') is not None)
    have_l = sum(1 for r in all_products.values() if r.get('市场价') is not None)
    stats.update({'unique': len(all_products), 'have_img': have_img,
                  'have_daifa': have_k, 'have_jicai': have_c, 'have_market': have_l})
    (out_dir / 'extract_stats.json').write_text(
        json.dumps(stats, ensure_ascii=False, indent=1), encoding='utf-8')

    print(f'== 汇总 == 唯一 SKU {len(all_products)}，有图 {have_img}，'
          f'有代发价 {have_k}，有集采价 {have_c}，有市场价 {have_l}')
    print(f'  产出 -> {out_dir}/products.jsonl')
    print(f'  商品身份：沿用编号 {pid_stats["reused"]}｜新编号 {pid_stats["new"]}｜'
          f'编号身份冲突 {pid_stats["identity_conflict"]}（P 序号只作展示，目录按 _sku_key 对齐）')
    print(f'  价格显示值：按 number_format 用 ROUND_HALF_UP 格式化，变化 {stats.get("display_changed", 0)} 个价格单元格'
          f'（变化处写 _raw_/_fmt_ 供 QC 回源；其余数值列不动）')


if __name__ == '__main__':
    sys.exit(main())
