# -*- coding: utf-8 -*-
"""把品名+内配重分类结果合并进主选品目录 JSON，并做身份与完整性校验。"""
import argparse
import collections
import csv
import json
from pathlib import Path

import catalog_runtime
import sku_identity
import pool_catalog


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--catalog', required=True)
    ap.add_argument('--reclassify', required=True)
    ap.add_argument('--out', required=True)
    args = ap.parse_args()
    data = pool_catalog.load_catalog(args.catalog)  # 旧目录缺品牌标签时自动补算
    with open(args.reclassify, encoding='utf-8-sig', newline='') as fh:
        rows = list(csv.DictReader(fh))
    use_sku = (int(data.get('schema_version') or 1) >= 2 and rows and
               any(str(r.get('稳定身份') or '') for r in rows))
    key_field = '稳定身份' if use_sku else '商品编号'
    by_key = {str(r.get(key_field) or ''): r for r in rows}
    if len(by_key) != len(rows):
        raise ValueError('重分类素材%s重复' % key_field)
    records = data.get('records') or []
    if len(records) != len(rows):
        raise ValueError('目录与重分类素材行数不一致：%d / %d' % (len(records), len(rows)))
    for rec in records:
        key = str(rec.get('sku_key') or '') if use_sku else str(rec.get('pid') or '')
        pid = str(rec.get('pid') or '')
        item = by_key.get(key)
        if not item:
            raise ValueError('重分类素材缺少商品（%s=%s，PID=%s）' % (key_field, key, pid))
        if not sku_identity.same_identity(rec, item, strict=use_sku):
            raise ValueError('商品身份不一致（%s=%s）：%s' % (key_field, key, pid))
        rec.update({
            'product_category': item['产品分类'],
            'primary_scene': item['主场景标签'],
            'scene_tags': item['场景标签'],
            'nature': item['性质族'],
            'inner_natures': item['内含性质族'],
            'classification_basis': item['分类依据'],
            'classification_confidence': item['分类置信度'],
            'review_status': item['复核状态'],
            'inner': item['内配'],
            'original_class': item['原大类'],
            'classification_version': catalog_runtime.CATALOG_VERSION,
        })
        catalog_runtime.validate_classification(rec)
    data['classification'] = {
        'version': catalog_runtime.CATALOG_VERSION,
        'basis': '品名+内配；易混淆品类经公开资料核查',
        'source_file': 'assets/catalog/catalog_reclassify.csv',
        'total': len(records),
        'category_counts': dict(collections.Counter(r['product_category'] for r in records)),
        'status_counts': dict(collections.Counter(r['status'] for r in records)),
        'online_document_modified': False,
    }
    pool_catalog.validate_catalog(data)
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    # 2026-12-11 兜底：写的是内置基准就先留时间戳备份
    from baseline_guard import backup_if_baseline
    backup_if_baseline(out, tag='固化覆盖')
    out.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
    print('目录固化：%d 条｜分类 %d 个｜状态 %s' % (
        len(records), len(data['classification']['category_counts']),
        '｜'.join('%s %d' % x for x in collections.Counter(r['status'] for r in records).items())))
    print('产出：%s' % out.resolve())


if __name__ == '__main__':
    main()
