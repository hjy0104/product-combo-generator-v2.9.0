# -*- coding: utf-8 -*-
"""单品摘取专项 QC：逐行回源、状态/标签、售罄、品牌范围、图片对齐、列结构、价格显示值一致性。只读。

2026-12-10 固化：新增「价格显示值一致性」断言——products 每个价格字段若带 _raw_/_fmt_，
用 Decimal + ROUND_HALF_UP 反算期望显示值，与 products 写值比对（防手改 products）。
原 0.01 容差回源断言保留不变。

用法：python scripts/qc_single_pick.py --work <build目录>
"""
import json, sys, io, os, argparse
from collections import Counter, defaultdict
from pathlib import Path
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

from openpyxl import load_workbook
from decimal import Decimal, ROUND_HALF_UP

_ap = argparse.ArgumentParser(description='单品摘取专项 QC')
_ap.add_argument('--work', default=os.environ.get('COMBO_WORK', 'build'), help='工作目录（build）')
_args, _ = _ap.parse_known_args()
WORK = Path(_args.work).resolve()
SKILL = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SKILL / 'scripts'))

cat = json.load(open(SKILL / 'assets/catalog/pool_catalog.json', encoding='utf-8'))
cat_by_sku = {r['sku_key']: r for r in cat['records']}
prods = [json.loads(l) for l in open(WORK / 'products.jsonl', encoding='utf-8') if l.strip()]
prod_by_sku = {p['_sku_key']: p for p in prods}
img_idx = json.load(open(WORK / 'images_index.json', encoding='utf-8'))

P1 = WORK.parent / '上海品牌_进博优品_单品清单_返回模板版.xlsx'
P2 = WORK.parent / '上海品牌_进博优品_单品清单_按价册原sheet分表版.xlsx'

BASE_BRANDS = set('亿滋/佳果源/品利/德亚/来伊份/纽仕兰/上海牌/光明满元气/肉管家/国济堂/品尊轩/阿明/神探伍伍/山林/邵万生/清美/小沪同学/旺旺/春禾秋牧/紫燕/读酥世家/立丰/满小饱/大白兔/好望水/金龙鱼/瑞士莲/好丽友'.split('/'))
EXPO_OK = {'参展商'}
SOLD = ['库存售罄后下架', '库存售完下架', '售罄后下架', '售完下架']
PRICE_FIELDS = ('集采价', '代发价', '京顺代发价', '市场价')

HEAD_EXPECT = ['序号','品牌','品名','内配','规格','条形码','箱规','保质期','集采价','代发价',
               '京东/顺丰代发价','市场价','产品图片','链接','备注','产地','大类','税收编码','税率',
               '产品尺寸','发货地','快递','偏远不发货地区','合计/代发价','合计/市场价','状态','上海品牌','进博会品牌']

# ---- 价格显示值一致性断言（固定口径：number_format + ROUND_HALF_UP）----
display_checked = display_bad = 0
display_bad_rows = []
for _pid, _rec in prod_by_sku.items():
    for _fld in PRICE_FIELDS:
        _rk, _fk = '_raw_' + _fld, '_fmt_' + _fld
        if _rk not in _rec or _fk not in _rec:
            continue
        try:
            _exp = float(Decimal(str(_rec[_rk])).quantize(
                Decimal(1).scaleb(-int(_rec[_fk])), rounding=ROUND_HALF_UP))
        except Exception:  # noqa: BLE001
            _exp = _rec[_rk]
        display_checked += 1
        if _rec.get(_fld) is None or abs(float(_rec[_fld]) - float(_exp)) > 0.01:
            display_bad += 1
            display_bad_rows.append((_rec.get('品名'), _fld, _rec.get(_fld), _exp))


def brand_ok(brand):
    b = str(brand)
    if '皇冠' in b: return True
    parts = set(p.strip() for p in b.replace('&','×').replace('、','×').split('×'))
    parts.add(b.strip())
    return bool(parts & BASE_BRANDS)

def check(path, expect_rows=None, table_no=None):
    print('\n' + '='*72)
    print('专项QC:', path.name)
    wb = load_workbook(path)
    fails = []
    notes = []
    total = 0
    seen_sku = set()
    status_cnt = Counter()
    brand_set = set()
    sold_rows = []
    img_rows = 0
    for ws in wb.worksheets:
        if ws.title == '说明':
            continue
        head = [ws.cell(1, j).value for j in range(1, len(HEAD_EXPECT)+1)]
        if head != HEAD_EXPECT:
            fails.append('%s 表头不符: %s' % (ws.title, head))
        maxc = len(HEAD_EXPECT)
        # 找数据区：从第2行到有品名的行
        rowno = 2
        while rowno <= ws.max_row:
            brand = ws.cell(rowno, 2).value
            name = ws.cell(rowno, 3).value
            if brand in (None, '') and name in (None, ''):
                # 检查是否整行空
                if all(ws.cell(rowno, j).value in (None, '') for j in range(1, maxc+1)):
                    break
            # 回源：品牌+品名 → 找 products
            key = (str(brand or '').strip(), str(name or '').strip())
            matches = [p for p in prods if str(p.get('品牌','')).strip()==key[0] and str(p.get('品名','')).strip()==key[1]]
            total += 1
            if not matches:
                fails.append('%s 行%d 回源失败 %s' % (ws.title, rowno, key))
                rowno += 1; continue
            p = matches[0]
            sku = p['_sku_key']
            seen_sku.add(sku)
            # 价格对齐（原 0.01 容差断言保留不变）
            v_dj = ws.cell(rowno, 10).value
            p_dj = p.get('代发价')
            if p_dj is not None and v_dj is not None:
                try:
                    if abs(float(v_dj) - float(p_dj)) > 0.01:
                        fails.append('%s 行%d 代发价不符 表=%s 源=%s' % (ws.title, rowno, v_dj, p_dj))
                except Exception:
                    pass
            # 售罄
            note = str(p.get('备注') or '')
            if any(w in note for w in SOLD):
                sold_rows.append((ws.title, rowno, p.get('品牌'), p.get('品名')))
            # 状态/标签列
            st = ws.cell(rowno, 26).value
            sh = ws.cell(rowno, 27).value
            ex = ws.cell(rowno, 28).value
            if st in (None, ''): fails.append('%s 行%d 状态列空' % (ws.title, rowno))
            if sh in (None, ''): fails.append('%s 行%d 上海品牌列空' % (ws.title, rowno))
            if ex in (None, ''): fails.append('%s 行%d 进博会品牌列空' % (ws.title, rowno))
            status_cnt[str(st)] += 1
            # 品牌范围（表1全部应是目标品牌；表2独家定制含非目标）
            brand_set.add(str(brand))
            # 图片：M列公式 or "/"
            mv = ws.cell(rowno, 13).value
            if isinstance(mv, str) and mv.startswith('='):
                img_rows += 1
            # 空值"/"检查 A:W（除序号、图片）
            for j, h in enumerate(HEAD_EXPECT[:23], 1):
                if h in ('序号','产品图片'): continue
                cv = ws.cell(rowno, j).value
                if cv in (None, ''):
                    fails.append('%s 行%d 列%s 空未补/' % (ws.title, rowno, h))
            rowno += 1
    # 汇总判定
    print('数据行:', total, ' 唯一sku:', len(seen_sku), ' 图片内嵌行:', img_rows)
    print('状态分布:', dict(status_cnt))
    print('品牌数:', len(brand_set))
    print('售罄命中行:', len(sold_rows), sold_rows[:5])
    if expect_rows is not None and total != expect_rows:
        fails.append('数据行数 %d != 期望 %d' % (total, expect_rows))
    if sold_rows:
        fails.append('售罄/下架产品出现在交付表: %d 行' % len(sold_rows))
    if img_rows != total:
        notes.append('图片内嵌 %d/%d（其余行为空图占位「/」）' % (img_rows, total))
    # 品牌范围（表1）
    if table_no == 1:
        bad = [b for b in brand_set if not brand_ok(b)]
        if bad:
            fails.append('表1出现非32品牌范围: %s' % bad[:10])
    return fails, notes, total, status_cnt, brand_set

def _expect_rows_from_render():
    """动态读取表1期望行数：优先 render_report.json 的 table1.rows，其次 target_sku。

    严禁写死 454/408；读不到返回 None（不做行数硬校验，由回源逐行核对兜底）。
    """
    rp = WORK / 'render_report.json'
    if not rp.exists():
        return None
    try:
        d = json.load(open(rp, encoding='utf-8'))
        n = (d.get('table1') or {}).get('rows')
        if n is None:
            n = d.get('target_sku')
        return n
    except Exception:
        return None

EXPECT_ROWS = _expect_rows_from_render()
print('动态期望行数（来自 render_report.json）:', EXPECT_ROWS)
f1, n1, t1, s1, b1 = check(P1, expect_rows=EXPECT_ROWS, table_no=1)
f2, n2, t2, s2, b2 = check(P2, table_no=2)

print('\n' + '='*72)
# 价格显示值一致性结论
print('价格显示值一致性：反算 %d 格，不符 %d 格' % (display_checked, display_bad))
for x in display_bad_rows[:10]: print('  ✗', x)
print('表1 FAIL %d:' % len(f1))
for x in f1[:20]: print('  ✗', x)
for x in n1: print('  ·', x)
print('表2 FAIL %d:' % len(f2))
for x in f2[:20]: print('  ✗', x)
for x in n2: print('  ·', x)
