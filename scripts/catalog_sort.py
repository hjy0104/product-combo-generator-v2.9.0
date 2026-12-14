# -*- coding: utf-8 -*-
"""主选品目录排序：同品类内按【独家+入仓】→【仅独家】→ 其他 三档排列。

排序口径（用户 2026-12-08）：
  1) 先按【产品分类】把相同品类的商品聚在一起；
  2) 品类内分三档：①【独家】+【入仓】双标签 ② 仅【独家】 ③ 其他产品；
  3) 同一档内，不同品牌按知名度等级 S > A > B > 未评级；
  4) 同一品牌内，按性价比（倍率 = 市场价 ÷ 代发价，越高越靠前）；
     倍率相同再按代发价低者优先，最后按品名/编号稳定兜底。

标签事实来源：当前 A/B 价册快照的【备注】列，按 sku_key 对齐；价册里查不到的
历史 SKU 才回退用目录【优先标记】判定（定制=独家近似，入仓照旧），并在
sort_basis 字段留痕。目录工作簿行序、pool_catalog.json 记录和 products_active.jsonl
都按同一顺序排列，使用时从前到后取商品即为优先级顺序。

用法：
    python scripts/catalog_sort.py --catalog assets/catalog/pool_catalog.json \
        --pool build/sort_pool/products.jsonl \
        --xlsx "assets/catalog/主选品目录（2026-12-06品牌标签版）.xlsx"
"""
import argparse
import collections
import json
import shutil
import sys
from datetime import datetime
from pathlib import Path

HERE = Path(__file__).resolve().parent
SKILL = HERE.parent
DEFAULT_CATALOG = SKILL / 'assets' / 'catalog' / 'pool_catalog.json'
SORT_VERSION = '2026-12-08.1'
TIER_ORDER = {'S': 0, 'A': 1, 'B': 2}
GROUP_ORDER = {'dual': 0, 'exclusive': 1, 'other': 2}
GROUP_LABEL = {'dual': '独家+入仓', 'exclusive': '仅独家', 'other': '其他'}
SORT_RULE = (
    '同品类聚在一起；品类内依次【独家+入仓】→【仅独家】→其他；'
    '档内先按品牌知名度 S>A>B>未评级，同品牌按性价比（市场价÷代发价，高者优先）；'
    '倍率相同按代发价低者优先。使用时从上到下取商品，即按此优先级。'
)


def _num(value):
    try:
        return float(value)
    except (TypeError, ValueError):
        return 0.0


def _text(value):
    return '/' if value in (None, '') else str(value)


def _tier_rank(value):
    return TIER_ORDER.get(str(value or '').strip().upper(), 3)


def index_pool_rows(rows):
    """把产品池行（可迭代 dict）按 sku_key 建索引。"""
    out = {}
    for row in rows or []:
        key = str(row.get('_sku_key') or row.get('sku_key') or '')
        if key:
            out[key] = row
    return out


def load_pool(path):
    """读产品池 JSONL，按 sku_key 建索引（没有则空字典）。"""
    if not path:
        return {}
    out = {}
    for line in Path(path).read_text(encoding='utf-8').splitlines():
        if not line.strip():
            continue
        row = json.loads(line)
        key = str(row.get('_sku_key') or row.get('sku_key') or '')
        if key:
            out[key] = row
    return out


def _from_pool(row):
    note = str(row.get('备注') or '')
    exclusive = '独家' in note
    warehouse = '入仓' in note
    ratio = 0.0
    market = _num(row.get('市场价'))
    price = _num(row.get('代发价'))
    if market > 0 and price > 0:
        ratio = market / price
    return exclusive, warehouse, ratio, price, '价册备注'


def _from_catalog(rec):
    tags = str(rec.get('priority_tags') or '')
    exclusive = '定制' in tags       # 目录【定制】标签由价册备注含 定制或独家 生成
    warehouse = '入仓' in tags
    return exclusive, warehouse, 0.0, 0.0, '目录优先标记（价册无此SKU）'


def annotate(records, pool_by_sku=None):
    """给每条目录记录写入标签、性价比、排序档与键；不会删改原有字段。"""
    pool_by_sku = pool_by_sku or {}
    for rec in records:
        sku = str(rec.get('sku_key') or '')
        pool_row = pool_by_sku.get(sku)
        if pool_row is None and rec.get('exclusive_tag') in ('是', '否'):
            # 刷新/回导时没有产品池可 join：沿用上一次已算好的标签与倍率。
            exclusive = rec.get('exclusive_tag') == '是'
            warehouse = rec.get('warehouse_tag') == '是'
            ratio = _num(rec.get('value_ratio'))
            price = _num(rec.get('value_price'))
            basis = _text(rec.get('sort_basis'))
        elif pool_row is not None:
            exclusive, warehouse, ratio, price, basis = _from_pool(pool_row)
        else:
            exclusive, warehouse, ratio, price, basis = _from_catalog(rec)
        group = ('dual' if exclusive and warehouse else
                 'exclusive' if exclusive else 'other')
        rec['exclusive_tag'] = '是' if exclusive else '否'
        rec['warehouse_tag'] = '是' if warehouse else '否'
        rec['value_ratio'] = round(ratio, 4)
        rec['value_price'] = round(price, 4)
        rec['sort_group'] = group
        rec['sort_group_label'] = GROUP_LABEL[group]
        rec['sort_basis'] = basis
    return records


def sort_key(rec):
    return (
        _text(rec.get('product_category')),
        GROUP_ORDER.get(str(rec.get('sort_group') or 'other'), 2),
        _tier_rank(rec.get('brand_tier')),
        -_num(rec.get('value_ratio')),
        _num(rec.get('value_price')),
        _text(rec.get('brand')),
        _text(rec.get('name')),
        _text(rec.get('pid')),
    )


def sort_catalog(data, pool_rows=None):
    """原地给目录 JSON 排序并写版本/规则留痕；返回 data。"""
    records = list(data.get('records') or [])
    if not records:
        raise ValueError('目录没有 records，无法排序')
    if isinstance(pool_rows, (str, Path)):
        pool_by_sku = load_pool(pool_rows)
    elif isinstance(pool_rows, dict):
        pool_by_sku = pool_rows
    else:
        pool_by_sku = index_pool_rows(pool_rows)
    annotate(records, pool_by_sku)
    records.sort(key=sort_key)
    data['records'] = records
    for rank, rec in enumerate(records, 1):
        rec['sort_rank'] = rank
    data['catalog_sort_version'] = SORT_VERSION
    data['catalog_sort_rule'] = SORT_RULE
    data['catalog_sort_at'] = datetime.now().astimezone().isoformat(timespec='seconds')
    return data


def verify(records):
    """自检：顺序、编号唯一、字段齐全、与规则一致；返回统计。"""
    errors = []
    seen = set()
    for rank, rec in enumerate(records, 2):
        for field in ('pid', 'sku_key', 'product_category', 'brand', 'name'):
            if rec.get(field) in (None, ''):
                errors.append('第%d行缺 %s' % (rank, field))
        if rec.get('pid') in seen:
            errors.append('第%d行商品编号重复：%s' % (rank, rec.get('pid')))
        seen.add(rec.get('pid'))
        if int(rec.get('sort_rank') or 0) != rank - 1:
            errors.append('第%d行排序序号不连续' % rank)
        if rank > 2 and sort_key(records[rank - 2]) > sort_key(rec):
            errors.append('第%d行未按排序键排列' % rank)
    stats = {
        'records': len(records),
        'categories': len({r.get('product_category') for r in records}),
        'groups': dict(collections.Counter(r.get('sort_group_label') for r in records)),
        'tiers': dict(collections.Counter(r.get('brand_tier') for r in records)),
        'sort_basis': dict(collections.Counter(r.get('sort_basis') for r in records)),
    }
    if errors:
        raise ValueError('目录排序自检失败：' + '；'.join(errors[:10]))
    return stats


def reorder_xlsx(xlsx_path, ordered_records, out_path=None):
    """按目录行序重排工作簿【主选品目录】表，保留单元格样式与行高。"""
    from openpyxl import load_workbook

    src = Path(xlsx_path)
    dst = Path(out_path).resolve() if out_path else src
    wb = load_workbook(src)
    ws = wb['主选品目录'] if '主选品目录' in wb.sheetnames else wb.worksheets[0]
    headers = [str(c.value or '').strip() for c in ws[1]]
    if '稳定身份' not in headers:
        raise ValueError('目录表缺少【稳定身份】列，禁止重排行序')
    sku_col = headers.index('稳定身份') + 1
    rows_by_sku = {}
    for row in ws.iter_rows(min_row=2):
        sku = str(row[sku_col - 1].value or '').strip()
        if not sku:
            continue
        cells = []
        for cell in row:
            cells.append({
                'value': cell.value,
                'style': cell._style,
                'number_format': cell.number_format,
                'comment': cell.comment,
                'hyperlink': cell.hyperlink,
            })
        height = ws.row_dimensions[row[0].row].height
        rows_by_sku[sku] = (cells, height)
    order = [str(r.get('sku_key') or '') for r in ordered_records]
    missing = [sku for sku in order if sku not in rows_by_sku]
    if missing:
        raise ValueError('目录表缺少%d个稳定身份，禁止按不完整表覆盖：%s' %
                         (len(missing), '、'.join(missing[:5])))
    for idx, sku in enumerate(order, 2):
        cells, height = rows_by_sku[sku]
        for col, payload in enumerate(cells, 1):
            cell = ws.cell(idx, col)
            cell.value = payload['value']
            cell._style = payload['style']
            cell.number_format = payload['number_format']
            cell.comment = payload['comment']
            cell.hyperlink = payload['hyperlink']
        ws.row_dimensions[idx].height = height
    if '目录说明' in wb.sheetnames:
        info = wb['目录说明']
        existing = {str(row[0].value or '').strip() for row in info.iter_rows(min_row=2)}
        if '产品排序规则' not in existing:
            info.append(['产品排序规则', SORT_RULE])
        if '排序版本' not in existing:
            info.append(['排序版本', SORT_VERSION + '（2026-12-08，默认已开）'])
        for row in info.iter_rows(min_row=2):
            if str(row[0].value or '').strip() in ('产品排序规则', '排序版本'):
                info.row_dimensions[row[0].row].height = 60
    dst.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dst)
    return dst


def main():
    ap = argparse.ArgumentParser(description='主选品目录按品类/标签/知名度/性价比排序')
    ap.add_argument('--catalog', default=str(DEFAULT_CATALOG), help='目录 JSON 路径')
    ap.add_argument('--pool', default='', help='当前产品池 products.jsonl（用于备注与倍率）')
    ap.add_argument('--xlsx', default='', help='同步重排目录工作簿的行序')
    ap.add_argument('--out', default='', help='输出目录 JSON；默认原地覆盖并留备份')
    ap.add_argument('--report', default='', help='排序统计报告路径')
    ap.add_argument('--no-backup', action='store_true', help='原地覆盖时不留备份（不推荐）')
    args = ap.parse_args()

    src = Path(args.catalog).resolve()
    if not src.exists():
        raise FileNotFoundError('目录不存在：%s' % src)
    data = json.loads(src.read_text(encoding='utf-8'))
    pool_by_sku = load_pool(args.pool)
    sort_catalog(data, pool_by_sku)
    stats = verify(data['records'])
    dst = Path(args.out).resolve() if args.out else src
    if dst == src and not args.no_backup:
        backup = src.with_name(src.name + '.bak_sort_' + datetime.now().strftime('%Y%m%d_%H%M%S'))
        shutil.copy2(src, backup)
        print('原目录备份：%s' % backup)
    dst.parent.mkdir(parents=True, exist_ok=True)
    dst.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
    if args.xlsx:
        xlsx = reorder_xlsx(args.xlsx, data['records'])
        print('目录表已重排：%s' % xlsx)
    if args.report:
        rp = Path(args.report).resolve()
        rp.parent.mkdir(parents=True, exist_ok=True)
        samples = {}
        for cat in sorted({str(r.get('product_category')) for r in data['records']}):
            samples[cat] = [
                '%s %s｜%s｜%s｜%.2fx' % (
                    r.get('pid'), r.get('brand'), r.get('sort_group_label'),
                    r.get('brand_tier'), _num(r.get('value_ratio')))
                for r in [x for x in data['records'] if x.get('product_category') == cat][:3]
            ]
        rp.write_text(json.dumps({'stats': stats, 'samples': samples},
                                 ensure_ascii=False, indent=2), encoding='utf-8')
        print('排序报告：%s' % rp)
    print('排序完成：%d 条 / %d 品类｜三档：%s' % (
        stats['records'], stats['categories'],
        '｜'.join('%s %d' % (k, v) for k, v in stats['groups'].items())))
    print('标签来源：%s' % '｜'.join('%s %d' % (k, v) for k, v in stats['sort_basis'].items()))
    print('排序规则：%s' % SORT_RULE)
    print('产出：%s' % dst)
    return data


if __name__ == '__main__':
    sys.exit(0 if main() else 1)
