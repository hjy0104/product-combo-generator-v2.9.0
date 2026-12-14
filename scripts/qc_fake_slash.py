#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""交付表「假空」体检：找出表内填了「/」但价册原文其实有值的格子。

2026-12-10 新增。起因：从目录/恢复清单补捞的记录只带部分字段，渲染时被「空值兜底」
静默补成「/」，与「价册原表为空」外观完全一致；而 QC 的逐格回源核对以同一份渲染记录为
基准（自证循环），于是整表自检全过、表却是错的。用户是靠肉眼对着原表发现的。

它与既有 QC 的分工：
  - qc_combo/qc_single 的「逐格核对」比的是「表 vs 渲染记录」→ 抓渲染写错
  - 本脚本比的是「表 vs 价册原文 products.jsonl」→ 抓记录本身就缺字段（假空）
两者缺一，假空就会漏过去。

用法：
  python qc_fake_slash.py --pool build/xxx/products.jsonl --xlsx 交付/xxx.xlsx
  python qc_fake_slash.py --pool ... --xlsx ... --out build/xxx/fake_slash.json
  （--pool 用 products.jsonl=全量原文；用 products_active.jsonl 则按活跃池核）

判定：
  假空(值缺失)  = 表内为空/「/」，记录里**没有这个 key**（装配丢字段）
  假空(值不符)  = 表内为空/「/」，记录里 key 在、**有值**（渲染丢值）
  真空         = 表内为空/「/」，记录里 key 在、值也为空（合法，占位符口径允许）
  无源         = 表内这行在池里找不到对应商品（按 品牌+归一化品名 匹配）
退出码：假空(合计) > 0 → 1；否则 0。可直接当闸门用。
"""
import argparse
import json
import re
import sys
from pathlib import Path

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).parent))
try:
    from render_combo import TPL
except Exception:  # 允许脱离技能单独跑
    TPL = ['序号', '品牌', '品名', '内配', '规格', '条形码', '箱规', '保质期',
           '集采价', '代发价', '京东/顺丰代发价', '市场价', '产品图片', '链接', '备注',
           '产地', '大类', '税收编码', '税率', '产品尺寸', '发货地', '快递', '偏远不发货地区']

# 交付表列名 → 价册记录字段名（只映射有差异的；同名自动对应）
FIELD_ALIAS = {'京东/顺丰代发价': '京顺代发价'}
EMPTY = ('', '/', '—', '-', 'nan', 'none', 'None')


def norm(s):
    return re.sub(r'\s+', '', str(s or ''))


def is_empty(v):
    return v is None or str(v).strip() in EMPTY


def load_pool(path):
    idx, allrecs = {}, []
    with open(path, encoding='utf-8') as f:
        for line in f:
            if not line.strip():
                continue
            r = json.loads(line)
            allrecs.append(r)
            idx.setdefault((norm(r.get('品牌')), norm(r.get('品名'))), r)
    return idx, allrecs


def scan(pool_path, xlsx_path):
    idx, allrecs = load_pool(pool_path)
    wb = load_workbook(xlsx_path, data_only=True)
    miss_key, miss_val, real_empty, no_src = [], [], [], []
    rows = 0
    for ws in wb.worksheets:
        if '规则' in ws.title or '说明' in ws.title:
            continue
        hdr = [str(c.value).replace('\n', '/') if c.value else '' for c in ws[1]]
        if '品牌' not in hdr or '品名' not in hdr:
            continue
        bi, ni = hdr.index('品牌') + 1, hdr.index('品名') + 1
        for row in range(2, ws.max_row + 1):
            brand, name = ws.cell(row, bi).value, ws.cell(row, ni).value
            if not brand or not name:
                continue
            rows += 1
            rec = idx.get((norm(brand), norm(name)))
            if rec is None:  # 品名匹配退化：品牌 + 品名前 10 字
                cand = [r for r in allrecs
                        if norm(r.get('品牌')) == norm(brand) and norm(name)[:10] in norm(r.get('品名'))]
                rec = cand[0] if cand else None
            if rec is None:
                no_src.append({'sheet': ws.title, 'row': row, '品牌': brand, '品名': name})
                continue
            for h in hdr:
                if h not in TPL or h in ('序号', '产品图片'):
                    continue
                if h not in hdr:
                    continue
                got = ws.cell(row, hdr.index(h) + 1).value
                if not is_empty(got):
                    continue
                fld = FIELD_ALIAS.get(h, h)
                item = {'sheet': ws.title, 'row': row, '品牌': brand,
                        '品名': str(name).replace('\n', ''), '字段': h}
                if fld not in rec:
                    item['原文'] = None
                    miss_key.append(item)
                elif is_empty(rec.get(fld)):
                    real_empty.append(item)
                else:
                    item['原文'] = str(rec.get(fld))[:60]
                    miss_val.append(item)
    return dict(rows=rows, miss_key=miss_key, miss_val=miss_val,
                real_empty=real_empty, no_src=no_src)


def main():
    ap = argparse.ArgumentParser(description='交付表假空体检（表 vs 价册原文）')
    ap.add_argument('--pool', required=True, help='products.jsonl / products_active.jsonl')
    ap.add_argument('--xlsx', required=True, help='交付表（主文件；兼容版可选）')
    ap.add_argument('--out', default='', help='明细 JSON 落盘路径')
    ap.add_argument('--quiet', action='store_true', help='只打印汇总')
    a = ap.parse_args()

    r = scan(a.pool, a.xlsx)
    fake = len(r['miss_key']) + len(r['miss_val'])
    print(f'数据行 {r["rows"]}｜假空 {fake}（缺字段 {len(r["miss_key"])} + 有值未写入 {len(r["miss_val"])}）'
          f'｜真空 {len(r["real_empty"])}｜无源 {len(r["no_src"])}')

    if not a.quiet:
        for tag, key in (('记录缺字段（装配丢字段）', 'miss_key'),
                         ('记录有值但表内是「/」（渲染丢值）', 'miss_val')):
            items = r[key]
            if not items:
                continue
            print(f'\n--- {tag}：{len(items)} 格 ---')
            from collections import Counter
            byrow = Counter((x['sheet'], x['品牌'], x['品名']) for x in items)
            for (sh, br, nm), n in byrow.most_common(10):
                print(f'   {n:>2} 格  [{sh[:10]}] {br} {nm[:26]}')
            cols = Counter(x['字段'] for x in items)
            print('   涉及列:', '、'.join(f'{k}×{v}' for k, v in cols.most_common()))

    if r['no_src']:
        print(f'\n--- 无源（池里找不到该商品）：{len(r["no_src"])} 行 ---')
        for x in r['no_src'][:8]:
            print(f'   [{x["sheet"][:10]}] 第{x["row"]}行 {x["品牌"]} {str(x["品名"])[:26]}')

    if a.out:
        Path(a.out).write_text(json.dumps(r, ensure_ascii=False, indent=1), encoding='utf-8')
        print(f'\n明细已写入 {a.out}')

    if fake:
        print('\n[FAIL] 存在假空：这些格子价册原文有值，交付表却显示「/」。'
              '按 L0-6 不许手工改表，必须回源补齐记录后重跑生成。')
        return 1
    print('\n[OK] 无假空。')
    return 0


if __name__ == '__main__':
    sys.exit(main())
