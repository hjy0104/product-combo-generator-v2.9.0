# -*- coding: utf-8 -*-
"""主选品目录：生成可维护目录草案、导入目录状态、输出活跃产品池。

原价册仍是价格/规格/图片的唯一事实来源；本目录只保存稳定商品身份
（sku_key = 品牌+品名+规格+内配 的哈希）、来源定位、选品状态和管理标签。
P#### 只是展示序号，绝不用来 join：在线价册插删行后序号必然漂移。
未显式启用目录时，原有流水线行为不变。

用法：
    python scripts/pool_catalog.py build --pool build/products.jsonl --out-dir build
    python scripts/pool_catalog.py refresh --pool build/products.jsonl \
        --out build/catalog_current.json --report build/catalog_refresh.json
    python scripts/pool_catalog.py build --pool build/products.jsonl --out-dir build \
        --base-catalog build/pool_catalog.json
    python scripts/pool_catalog.py import-xlsx --xlsx 主选品目录草案.xlsx \
        --catalog build/pool_catalog.json --out build/pool_catalog.json
    python scripts/pool_catalog.py apply --pool build/products.jsonl \
        --catalog build/pool_catalog.json --out build/products_active.jsonl
    python scripts/pool_catalog.py upgrade-tags \
        --catalog assets/catalog/pool_catalog.json \
        --xlsx "assets/catalog/主选品目录（2026-12-06品牌标签版）.xlsx"
    python scripts/catalog_sort.py --catalog assets/catalog/pool_catalog.json \
        --pool build/sort_pool/products.jsonl \
        --xlsx "assets/catalog/主选品目录（2026-12-06品牌标签版）.xlsx"
    python scripts/pool_catalog.py dedup-existing \
        --catalog assets/catalog/pool_catalog.json --pool build/products.jsonl \
        --xlsx "assets/catalog/主选品目录（2026-12-06品牌标签版）.xlsx"
"""
import argparse
import collections
import json
import os
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path

import nature_map
import scene_cluster
import catalog_runtime
import sku_identity
import brand_tags
import catalog_sort
import fine_scene

HERE = Path(__file__).resolve().parent
SKILL = HERE.parent
CONFIG = SKILL / 'assets' / 'selection.json'
# 2026-12-12 多节日特化：节日标签的事实源（items.<src>.festival），换册只改此配置
SOURCES_CONFIG = SKILL / 'assets' / 'sources.config.json'
POLICY_FILE = SKILL / 'assets' / 'brand_whitelist_2026_12_05.json'
STATUSES = ('active', 'paused', 'excluded', 'review')
STATUS_LABELS = {
    'active': '启用',
    'paused': '暂停',
    'excluded': '长期排除',
    'review': '待核对',
}
SOLDOUT_WORDS = ('库存售罄后下架', '库存售完下架', '售罄后下架', '售完下架')
GIFT_WORDS = ('礼盒', '礼袋', '提篮', '礼包', '福袋', '礼')
# 2026-12-11 用户拍板「主选品目录全量开放」：
#   ① 白名单全开（brands.open_all=true）：品牌不再是准入门槛；目录层白名单状态一律「已放行」，
#      品牌知名度 S/A/B 评级与四档优先只做排序，不是门槛；
#   ② 新价册默认放行：新商品/身份变更商品自动轻量分类后直接 active，只有
#      售罄下架（价册备注，代码硬过滤照旧）、stoplist（用户通知停用）、同品牌+品名歧义
#      （识别问题，盲目启用会混入错误价格）三类例外；
#   ③ assets/stoplist.json：要停用某产品就把品牌名（整词）或品名关键词（子串）加进 names，
#      同步时命中商品置 paused、状态说明「用户通知停用（stoplist）」。
STOPLIST_FILE = SKILL / 'assets' / 'stoplist.json'
STOPLIST_REASON = '用户通知停用（stoplist）'
OPEN_ALL_DATE = '2026-12-11'
OPEN_ALL_BASIS = '开放口径自动分类（用户 %s 拍板全量启用）' % OPEN_ALL_DATE
OPEN_ALL_VERSION = '2026-12-11.1'
_SEL_CACHE = {}


def _selection():
    """读 assets/selection.json（带缓存）；缺失/损坏返回 {}，不改变旧行为。"""
    if 'cfg' not in _SEL_CACHE:
        try:
            _SEL_CACHE['cfg'] = json.loads(CONFIG.read_text(encoding='utf-8'))
        except (OSError, ValueError):
            _SEL_CACHE['cfg'] = {}
    return _SEL_CACHE['cfg']


def brands_open_all():
    """白名单是否全量开放（selection.json brands.open_all=true，2026-12-11 用户拍板）。"""
    return bool((_selection().get('brands') or {}).get('open_all'))


def stoplist_names():
    """用户通知停用清单（assets/stoplist.json names）；缺失/损坏按空处理。"""
    try:
        data = json.loads(STOPLIST_FILE.read_text(encoding='utf-8'))
    except (OSError, ValueError):
        return []
    return [str(x).strip() for x in (data.get('names') or []) if str(x).strip()]


def stoplist_hit(row):
    """stoplist 命中判定：品牌名整词（归一化后全等）或品名子串。返回命中的关键词，未命中 ''。"""
    names = stoplist_names()
    if not names:
        return ''
    brand = str(row.get('品牌') or '').strip()
    name = str(row.get('品名') or '').strip()
    for kw in names:
        if brand and _norm_brand(brand) == _norm_brand(kw):
            return kw
        if name and kw in name:
            return kw
    return ''
# 2026-12-10 目录随价册更新：真正新增 SKU 走「自动轻量分类」——进目录 records 可被单品摘取，
# 但倍率/售罄/身份歧义仍由 auto_status 独立判定（不达标 -> review，不进组合活跃池）。
# review_status 合法枚举在原有「已判/已按内配复核/需复核」之外增加「自动通过」。
AUTO_CLASSIFY_VERSION = '2026-12-10.1'
AUTO_CLASSIFY_BASIS = '新SKU自动轻量分类（品名+大类，待人工细复核）'
AUTO_CLASSIFY_REVIEW_STATUS = '自动通过'
AUTO_CLASSIFY_CONFIDENCE = '自动'


def auto_classify_new(rec, row):
    """对 bridge_kind=='new' 的记录按现算 nature_map/scene_cluster 回填分类字段。

    分类值现算同源（不硬编码、不复制旧值）；只改「分类维度 + review_status」，
    status/auto_status（倍率、售罄、白名单）保持 make_record 的独立判定不动。
    identity_changed / ambiguous 不走这里，仍进「需复核」待人工核对。
    """
    nature_key, _ = nature_map.nature_of(row)
    cluster_key, _ = scene_cluster.cluster_of(row)
    nature_label = nature_map.label_of(nature_key)
    scene_label = scene_cluster.label_of(cluster_key)
    rec['product_category'] = nature_label
    rec['nature'] = nature_label
    rec['inner_natures'] = nature_label
    rec['scene_tags'] = scene_label
    rec['primary_scene'] = scene_label
    rec['classification_basis'] = AUTO_CLASSIFY_BASIS
    rec['classification_confidence'] = AUTO_CLASSIFY_CONFIDENCE
    rec['review_status'] = AUTO_CLASSIFY_REVIEW_STATUS
    rec['classification_version'] = AUTO_CLASSIFY_VERSION
    return rec
# 2026-12-08 用户明确：主选品目录按相同产品条码只保留一个产品。
# 只有纯数字 8~20 位才算有效条码；「自组无条码/无条码/待更新/组合无条码」以及
# 「羊蝎子：697…\n羊排：697…」这类多值文本是价册占位说明，一律不参与去重。
BARCODE_VERSION = '2026-12-08.1'
BARCODE_RULE = (
    '主选品目录按相同产品条码只保留一个产品；仅纯数字8~20位视为有效条码，'
    '价册占位文本（自组无条码/无条码/待更新/组合无条码/多值条码）不参与去重；'
    '同条码组内先保留【启用】商品，再按目录优先级 sort_rank 取最靠前的一条；'
    '保留商品的品牌/品名/规格/内配身份不变，被去重商品不再进入活跃池。'
)
BARCODE_RE = re.compile(r'^\d{8,20}$')
HEADERS = [
    '商品编号', '品牌', '品名', '目录状态', '自动判定', '状态说明',
    '场景标签', '性质族', '优先标记', '来源价册', '来源工作表',
    '来源行号', '管理备注',     '白名单状态', '白名单依据', '品牌知名度', '礼品装',
    '产品分类', '主场景标签', '新主场景标签', '新场景标签', '内含性质族',
    '分类依据', '分类置信度', '复核状态', '内配', '原大类',
    '稳定身份', '规格', '条形码', '上海品牌', '品上海', '进博会品牌',
]
BRAND_HEADERS = [
    '品牌字段', 'SKU数', 'A册款数', 'B册款数', '礼品装数', '双标签数', '独家款数',
    '白名单状态', '白名单依据', '依据来源', '品牌等级', '启用数', '暂停数', '待核对数', '长期排除数',
    '上海品牌', '品上海', '进博会品牌',
]
REQUIRED = ('商品编号', '品牌', '品名', '目录状态', '自动判定', '状态说明',
            '场景标签', '性质族', '优先标记', '来源价册', '来源工作表',
            '来源行号', '管理备注', 'whitelist_status', 'whitelist_reason',
            'brand_tier', 'gift_pack')


def norm_barcode(value):
    """只把纯数字 8~20 位当有效条码；占位文本/多值条码返回 '/'，不参与去重。"""
    text = str(value or '').strip()
    return text if BARCODE_RE.fullmatch(text) else '/'


def _dedup_rank(rec):
    """同条码组内保留顺序：启用的优先，其次目录优先级（sort_rank 小者靠前）。"""
    try:
        rank = int(rec.get('sort_rank') or 10 ** 9)
    except (TypeError, ValueError):
        rank = 10 ** 9
    return (0 if rec.get('status') == 'active' else 1, rank, str(rec.get('pid') or ''))


def dedup_by_barcode(data):
    """按有效条码去重，原地返回 (data, report)。无效条码一律保留，不做合并。"""
    records = list(data.get('records') or [])
    groups = collections.defaultdict(list)
    for rec in records:
        bc = norm_barcode(rec.get('barcode'))
        rec['barcode'] = bc
        if bc != '/':
            groups[bc].append(rec)
    kept, removed = [], []
    for bc, items in groups.items():
        ordered = sorted(items, key=_dedup_rank)
        winner, losers = ordered[0], ordered[1:]
        kept.append(winner)
        for rec in losers:
            removed.append({
                'barcode': bc,
                'kept_pid': str(winner.get('pid') or '/'),
                'kept_sku_key': str(winner.get('sku_key') or '/'),
                'kept_name': str(winner.get('name') or '/'),
                'removed_pid': str(rec.get('pid') or '/'),
                'removed_sku_key': str(rec.get('sku_key') or '/'),
                'removed_name': str(rec.get('name') or '/'),
                'removed_status': str(rec.get('status') or '/'),
                'reason': '同条码只保留一个产品（保留启用且目录优先级最高者）',
            })
    keep_ids = {id(rec) for rec in kept}
    no_barcode = [rec for rec in records if norm_barcode(rec.get('barcode')) == '/']
    ordered_kept = [rec for rec in records if id(rec) in keep_ids] + no_barcode
    ordered_kept.sort(key=lambda rec: int(rec.get('sort_rank') or 10 ** 9))
    data['records'] = ordered_kept
    for rank, rec in enumerate(ordered_kept, 1):
        rec['sort_rank'] = rank
    dup_groups = {bc: items for bc, items in groups.items() if len(items) > 1}
    report = {
        'version': BARCODE_VERSION,
        'rule': BARCODE_RULE,
        'records_before': len(records),
        'records_after': len(ordered_kept),
        'duplicate_groups': len(dup_groups),
        'removed_count': len(removed),
        'no_barcode_kept': len(no_barcode),
        'removed_items': removed,
    }
    data['barcode_dedup'] = report
    return data, report


def read_jsonl(path):
    with Path(path).open(encoding='utf-8') as fh:
        return [json.loads(line) for line in fh if line.strip()]


def write_jsonl(path, rows):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open('w', encoding='utf-8') as fh:
        for row in rows:
            fh.write(json.dumps(row, ensure_ascii=False) + '\n')


def load_catalog(path):
    data = json.loads(Path(path).read_text(encoding='utf-8'))
    if int(data.get('schema_version') or 0) not in (1, 2) or not isinstance(data.get('records'), list):
        raise ValueError('目录格式不受支持：需要 schema_version=1 或 2，且 records 为数组')
    # 品牌标签是自动字段：旧目录缺字段时按资料库补算，不按 P#### 或人工填写继承。
    upgraded = 0
    for rec in data.get('records') or []:
        if any(rec.get(key) in (None, '') for key in brand_tags.FIELDS):
            rec.update(brand_tags.tags_for_row(rec))
            upgraded += 1
    for item in data.get('brand_summary') or []:
        if any(item.get(key) in (None, '') for key in brand_tags.FIELDS):
            item.update(brand_tags.tags_for_brand(item.get('brand')))
    if upgraded:
        data['brand_tags_upgraded'] = upgraded
    return data


def _norm_brand(value):
    return ''.join(str(value or '').replace('×', 'x').split()).casefold()


def _brand_keys(value):
    import re
    return {_norm_brand(x) for x in re.split(r'[×xX/、]', str(value or '')) if x.strip()}


def allowed_brand_keys():
    cfg = json.loads(CONFIG.read_text(encoding='utf-8'))
    brands = cfg.get('brands') or {}
    values = list(brands.get('allow_recognized') or [])
    if brands.get('include_house', True):
        values += list(brands.get('allow_house') or [])
    values += list(brands.get('shanghai') or [])
    keys = set()
    for value in values:
        keys |= _brand_keys(value)
    return keys


def _load_brand_policy():
    if not POLICY_FILE.exists():
        return {}
    data = json.loads(POLICY_FILE.read_text(encoding='utf-8'))
    return {str(x.get('brand') or ''): x for x in data.get('added') or []}


def _brand_policy_one(row):
    """Return whitelist status and the exact allow-list/policy reasons that matched.

    2026-12-11 用户拍板白名单全量开放（brands.open_all=true）：白名单结构保留
    （供品牌知名度评级/四档排序），但不再是准入门槛——一律「已放行」。
    """
    if brands_open_all():
        cfg = json.loads(CONFIG.read_text(encoding='utf-8'))
        brands = cfg.get('brands') or {}
        groups = [
            ('allow_recognized', '全国知名/区域老字号/用户放行特色品牌'),
            ('allow_house', '自家独家定制/主推'),
            ('shanghai', '上海本地品牌'),
        ]
        keys = _brand_keys(row.get('品牌'))
        reasons = ['白名单全量开放（%s 用户拍板，open_all=true）' % OPEN_ALL_DATE]
        for group, label in groups:
            values = list(brands.get(group) or [])
            if group == 'allow_house' and not brands.get('include_house', True):
                continue
            group_keys = set()
            for value in values:
                group_keys |= _brand_keys(value)
            if keys & group_keys:
                reasons.append(label)
        return '已放行', '；'.join(dict.fromkeys(reasons))
    cfg = json.loads(CONFIG.read_text(encoding='utf-8'))
    brands = cfg.get('brands') or {}
    groups = [
        ('allow_recognized', '全国知名/区域老字号/用户放行特色品牌'),
        ('allow_house', '自家独家定制/主推'),
        ('shanghai', '上海本地品牌'),
    ]
    keys = _brand_keys(row.get('品牌'))
    reasons = []
    for group, label in groups:
        values = list(brands.get(group) or [])
        if group == 'allow_house' and not brands.get('include_house', True):
            continue
        group_keys = set()
        for value in values:
            group_keys |= _brand_keys(value)
        if keys & group_keys:
            reasons.append(label)
    for brand, policy in _load_brand_policy().items():
        if keys & _brand_keys(brand):
            reasons.append('%s：%s' % (policy.get('type') or '用户放行', policy.get('reason') or '/'))
    if '独家' in str(row.get('备注') or ''):
        reasons.append('含【独家】产品（用户2026-12-05要求独家品牌全部放行）')
    if reasons:
        return '已放行', '；'.join(dict.fromkeys(reasons))
    return '未放行', '未列入白名单（无独家标签，且未确认地方特色/线下老店背景）'


def brand_policy(row):
    """Accept one product or a brand's product list and aggregate exact reasons."""
    if isinstance(row, list):
        statuses, reasons = set(), []
        for item in row:
            status, reason = _brand_policy_one(item)
            statuses.add(status)
            reasons.extend(str(reason).split('；'))
        if '已放行' in statuses:
            return '已放行', '；'.join(dict.fromkeys(reasons))
        return '未放行', '未列入白名单（无独家标签，且未确认地方特色/线下老店背景）'
    return _brand_policy_one(row)


def brand_policy_sources(rows):
    keys = _brand_keys(rows[0].get('品牌')) if rows else set()
    sources = []
    for brand, policy in _load_brand_policy().items():
        if keys & _brand_keys(brand):
            sources.extend(str(x) for x in policy.get('sources') or [])
    if any('独家' in str(x.get('备注') or '') for x in rows):
        sources.append('A/B价册备注含【独家】')
    return '；'.join(dict.fromkeys(sources)) or '/'


def auto_status(row, allow_keys):
    note = str(row.get('备注') or '')
    if any(word in note for word in SOLDOUT_WORDS):
        return 'excluded', '价册备注含售罄/售完下架，永久排除'
    # 2026-12-11 用户通知停用清单：stoplist 命中即暂停（品牌整词或品名子串）。
    _hit = stoplist_hit(row)
    if _hit:
        return 'paused', STOPLIST_REASON + '：%s' % _hit
    if brands_open_all():
        # 2026-12-11 用户拍板：白名单全量开放 + 倍率门槛取消，目录是唯一筛选口径——
        # 新价册商品默认放行；只有售罄下架（上面已拦）与 stoplist（上面已拦）会停用。
        return 'active', '白名单全量开放（%s）：默认放行，筛选以目录人工维护为准' % OPEN_ALL_DATE
    cost, market = row.get('代发价'), row.get('市场价')
    if not isinstance(cost, (int, float)) or cost <= 0:
        return 'review', '代发价缺失或不是有效数字'
    if not isinstance(market, (int, float)) or market <= 0:
        return 'review', '市场价缺失或不是有效数字'
    ratio = market / cost
    if not 1.2 <= ratio <= 3.0:
        return 'review', '市场价÷代发价=%.2f，不在1.2~3.0' % ratio
    if not (_brand_keys(row.get('品牌')) & allow_keys):
        return 'paused', '品牌不在当前白名单，暂停参与'
    return 'active', '价格、倍率、品牌均通过基础门槛'


def _festival_for_src(src):
    """按来源册 src 返回应打的节日标签（配置驱动，2026-12-12 多节日特化入口）。

    事实源是 assets/sources.config.json 的 items.<src>.festival。当前 items.A.festival
    = "春节特刊"，与改造前硬编码完全一致。将来 A 册换成端午/中秋价册时，只需把该字段
    改成对应节日名，refresh 重建目录即自动打新标签；本函数不内置任何端午/中秋字样，
    当前绝不打端午/中秋标签。配置缺失或该 src 没配 festival 时，仅 src=='A' 回退
    "春节特刊"以保证历史任务逐字节零回归，其它 src 一律不打节日标签。
    """
    try:
        cfg = json.loads(SOURCES_CONFIG.read_text(encoding='utf-8'))
        item = (cfg.get('items') or {}).get(str(src or '')) or {}
        fest = str(item.get('festival') or '').strip()
        if fest:
            return fest
    except (OSError, ValueError, TypeError):
        pass
    return '春节特刊' if str(src or '') == 'A' else None


def make_record(row, allow_keys):
    nature, _ = nature_map.nature_of(row)
    cluster, _ = scene_cluster.cluster_of(row)
    status, reason = auto_status(row, allow_keys)
    rec_scene = scene_cluster.label_of(cluster) if cluster else '未判定'
    rec_nature = nature_map.label_of(nature)
    whitelist_status, whitelist_reason = brand_policy(row)
    brand_tier = str(row.get('_brand_tier') or '未评级').upper()
    if brand_tier not in ('S', 'A', 'B'):
        brand_tier = '未评级'
    gift_pack = '是' if any(w in str(row.get('品名') or '') for w in GIFT_WORDS) else '否'
    brand_tag_values = brand_tags.tags_for_row(row)
    note = str(row.get('备注') or '')
    tags = []
    if '定制' in note or '独家' in note:
        tags.append('定制')
    if '入仓' in note:
        tags.append('入仓')
    if str(row.get('_brand_tier') or '').upper() in ('S', 'A'):
        tags.append('知名品牌')
    _fest = _festival_for_src(row.get('_src'))
    if _fest:
        tags.append(_fest)
    return {
        'pid': str(row.get('_pid') or ''),
        # 稳定身份：目录与产品池只按 sku_key join，P#### 仅供人阅读。
        'sku_key': sku_identity.resolve_key(row),
        'spec': str(row.get('规格') or '/'),
        # 2026-12-08 条码去重：仅记录有效数字条码，占位文本一律填 /。
        'barcode': norm_barcode(row.get('条形码')),
        'brand': str(row.get('品牌') or ''),
        'name': str(row.get('品名') or ''),
        'status': status,
        'auto_status': status,
        'status_reason': reason,
        'scene_tags': rec_scene,
        'nature': rec_nature,
        'priority_tags': '、'.join(tags) or '/',
        'src': str(row.get('_src') or '/'),
        'sheet': str(row.get('_sheet') or '/'),
        'row': row.get('_row') or '/',
        'note': '/',
        'whitelist_status': whitelist_status,
        'whitelist_reason': whitelist_reason,
        'brand_tier': brand_tier,
        'gift_pack': gift_pack,
        **brand_tag_values,
        # 重分类字段由 base-catalog 保留；新商品必须重新分类后才能启用。
        'product_category': '/', 'primary_scene': '/', 'scene_tags': rec_scene,
        'nature': rec_nature, 'inner_natures': rec_nature,
        'classification_basis': '旧版品名/大类判定，待按品名+内配复核',
        'classification_confidence': '待复核', 'review_status': '需复核',
        'inner': str(row.get('内配') or '/'), 'original_class': str(row.get('大类') or '/'),
        'classification_version': '',
    }


def validate_catalog(data):
    seen = set()
    seen_sku = set()
    seen_barcode = set()
    errors = []
    is_v2 = int(data.get('schema_version') or 1) >= 2
    for i, rec in enumerate(data.get('records') or [], 2):
        pid = str(rec.get('pid') or '')
        if not pid or pid in seen:
            errors.append('第%d行商品编号为空或重复：%s' % (i, pid or '/'))
        seen.add(pid)
        bc = norm_barcode(rec.get('barcode'))
        if bc != '/':
            if bc in seen_barcode:
                errors.append('第%d行产品条码重复：%s（%s）；主选品目录按条码只保留一个产品，'
                              '先跑 pool_catalog.py dedup-existing' % (i, bc, pid or '/'))
            seen_barcode.add(bc)
        if is_v2:
            sku = str(rec.get('sku_key') or '')
            if not sku or sku in seen_sku:
                errors.append('第%d行稳定身份为空或重复：%s' % (i, sku or '/'))
            seen_sku.add(sku)
            if not str(rec.get('spec') or ''):
                errors.append('第%d行规格字段为空' % i)
        if rec.get('status') not in STATUSES:
            errors.append('第%d行目录状态无效：%s' % (i, rec.get('status')))
        if rec.get('review_status') == '需复核' and rec.get('status') == 'active':
            errors.append('第%d行商品尚未完成品名+内配分类，不能启用' % i)
        for key in ('brand', 'name', 'status_reason', 'scene_tags', 'nature',
                    'priority_tags', 'src', 'sheet', 'row', 'note',
                    'whitelist_status', 'whitelist_reason', 'brand_tier', 'gift_pack') + brand_tags.FIELDS:
            if rec.get(key) in (None, ''):
                errors.append('第%d行字段%s为空' % (i, key))
        expected_tags = brand_tags.tags_for_brand(rec.get('brand'))
        for key in brand_tags.FIELDS:
            if str(rec.get(key) or '') != expected_tags[key]:
                errors.append('第%d行品牌标签【%s】与资料库不一致（应刷新目录，不要手改）'
                              % (i, brand_tags.HEADERS[key]))
    if errors:
        raise ValueError('目录校验失败：' + '；'.join(errors[:20]))
    return len(seen)


def summarize_brands(rows, records):
    """One row per raw brand field, with latest-pool and catalog-status counts."""
    by_brand = collections.defaultdict(list)
    for row in rows:
        by_brand[str(row.get('品牌') or '/')].append(row)
    recs_by_brand = collections.defaultdict(list)
    for rec in records:
        recs_by_brand[str(rec.get('brand') or '/')].append(rec)
    summary = []
    for brand, items in sorted(by_brand.items(), key=lambda kv: (-len(kv[1]), kv[0])):
        policy_status, policy_reason = brand_policy(items)
        tiers = sorted({str(x.get('_brand_tier') or '未评级').upper() for x in items})
        tier = tiers[0] if len(tiers) == 1 else '、'.join(tiers)
        statuses = collections.Counter(x.get('status') for x in recs_by_brand.get(brand, []))
        summary.append({
            'brand': brand,
            'sku': len(items),
            'src_a': sum(str(x.get('_src') or '') in ('A', 'A+B') for x in items),
            'src_b': sum(str(x.get('_src') or '') in ('B', 'A+B') for x in items),
            'gift': sum(any(w in str(x.get('品名') or '') for w in GIFT_WORDS) for x in items),
            'dual': sum('独家' in str(x.get('备注') or '') and '入仓' in str(x.get('备注') or '') for x in items),
            'exclusive': sum('独家' in str(x.get('备注') or '') for x in items),
            'whitelist_status': policy_status,
            'whitelist_reason': policy_reason,
            'policy_sources': brand_policy_sources(items),
            'brand_tier': tier,
            **brand_tags.tags_for_brand(brand),
            'active': statuses.get('active', 0),
            'paused': statuses.get('paused', 0),
            'review': statuses.get('review', 0),
            'excluded': statuses.get('excluded', 0),
        })
    return summary


def _legacy_compatible(old, new):
    """旧目录缺规格时的迁移兼容判定：品牌+品名严格相同，且内配/规格不冲突。"""
    oi, ni = sku_identity.identity(old), sku_identity.identity(new)
    for field in ('inner', 'spec'):
        ov = oi[field].strip('/') if field == 'inner' else oi[field]
        nv = ni[field].strip('/') if field == 'inner' else ni[field]
        if ov and nv and ov != nv:
            return False
    return True


def build_catalog(pool_path, out_dir, base_catalog=None, write_xlsx=True):
    """按当前产品池建目录。

    旧目录只允许按稳定身份（v2 的 sku_key；v1 唯一同品牌+品名且内配不冲突）
    继承人工状态与分类；绝不再按 P#### 序号继承——在线价册插删行后序号必然漂移。
    身份变了或匹配有歧义的商品一律按新商品处理（需复核、不进活跃池），并写进报告。
    """
    rows = read_jsonl(pool_path)
    allow_keys = allowed_brand_keys()
    old_records = []
    if base_catalog:
        old_records = list(load_catalog(base_catalog).get('records') or [])
    old_by_sku = {str(r.get('sku_key')): r for r in old_records if r.get('sku_key')}
    old_by_name = collections.defaultdict(list)
    for old in old_records:
        old_by_name[sku_identity.legacy_name_key(old)].append(old)

    records = []
    auto_migrated = 0
    bridge = collections.Counter()
    identity_changed, ambiguous = [], []
    for row in rows:
        rec = make_record(row, allow_keys)
        sku = rec['sku_key']
        previous = old_by_sku.get(sku)
        # 逐行桥接类别：真正新增才='new'（自动轻量分类）；身份变更/歧义仍进待核对。
        fallback_kind = 'new'
        if previous:
            if not sku_identity.same_identity(previous, rec, strict=True):
                raise ValueError('稳定身份哈希碰撞：%s %s' % (sku, rec['name']))
            bridge['sku_key'] += 1
        else:
            same_name = old_by_name.get(sku_identity.legacy_name_key(rec), [])
            compat = [x for x in same_name if _legacy_compatible(x, rec)]

            def _legacy_score(old):
                # 旧目录跨册重复时，用来源册+工作表做一次性迁移的确定性裁决；
                # 仅供 v1→v2 迁移，v2 日常对齐只看 sku_key，不依赖行号/工作表。
                score = 0
                if str(old.get('src') or '') == str(row.get('_src') or ''):
                    score += 2
                if str(old.get('sheet') or '') == str(row.get('_sheet') or ''):
                    score += 1
                return score

            if compat:
                best = max(_legacy_score(x) for x in compat)
                compat = [x for x in compat if _legacy_score(x) == best]
            if len(compat) == 1 and not compat[0].get('sku_key'):
                # 旧版 v1 目录没有稳定身份：只在唯一匹配时做一次性迁移桥。
                previous = compat[0]
                bridge['legacy_brandname'] += 1
            elif same_name:
                kind = 'ambiguous' if len(compat) > 1 else 'identity_changed'
                bridge[kind] += 1
                fallback_kind = kind   # 歧义仍进待核对；身份变更按新商品自动分类直接放行（2026-12-11）
                detail = {
                    'sku_key': sku, 'old_pid': str(same_name[0].get('pid') or '/'),
                    'brand': rec['brand'], 'name': rec['name'],
                    'spec': rec['spec'], 'inner': rec.get('inner') or '/',
                    'candidates': [str(x.get('pid') or '/') for x in same_name[:5]],
                }
                (ambiguous if kind == 'ambiguous' else identity_changed).append(detail)
            else:
                bridge['new'] += 1
        if previous:
            rec['inherited_from'] = str(previous.get('sku_key') or 'PID:' + str(previous.get('pid') or '/'))
            rec['bridge_kind'] = 'sku_key' if previous.get('sku_key') else 'legacy_brandname'
            # 人工状态（与旧自动判定不同）与备注永远保留；旧状态若等于旧自动判定，
            # 则视为纯自动状态，随最新价册、价格和白名单一起迁移。
            if previous.get('status') not in (None, ''):
                rec['status'] = previous['status']
            if previous.get('note') not in (None, ''):
                rec['note'] = previous['note']
            # 分类是独立管理维度，不随价格/白名单自动迁移而覆盖。
            for key in ('product_category', 'primary_scene', 'scene_tags', 'nature',
                        'inner_natures', 'classification_basis', 'classification_confidence',
                        'review_status', 'inner', 'original_class', 'classification_version'):
                if previous.get(key) not in (None, ''):
                    rec[key] = previous[key]
            if (previous.get('status') == previous.get('auto_status') and
                    rec['bridge_kind'] == 'sku_key'):
                if rec['status'] != rec['auto_status']:
                    auto_migrated += 1
                rec['status'] = rec['auto_status']
        else:
            rec['inherited_from'] = '/'
            rec['bridge_kind'] = fallback_kind
            # 真正新增 SKU 与身份变更（规格/内配有改，按新商品）都走自动轻量分类：
            # 分类值现算同源、复核状态「自动通过」，status 由 make_record/auto_status 独立判定
            # （2026-12-11 全量开放口径下默认 active）。唯一例外是歧义（fallback_kind=='ambiguous'）：
            # 同品牌+品名多条无法判定身份，盲目启用会混入错误价格，仍进「需复核」待人工核对。
            if rec['bridge_kind'] in ('new', 'identity_changed'):
                auto_classify_new(rec, row)
                if rec['bridge_kind'] == 'identity_changed':
                    rec['classification_basis'] = (
                        '身份变更（规格/内配有改）按新商品处理；' + OPEN_ALL_BASIS)
                    rec['classification_version'] = OPEN_ALL_VERSION
        if rec.get('review_status') == '需复核' and rec.get('status') == 'active':
            rec['status'] = 'review'
            rec['status_reason'] = '新商品或身份有变更，尚未按品名+内配完成分类，暂不参与选品'
        records.append(rec)

    bridge_report = {
        'policy': '目录只按 sku_key=品牌+品名+规格+内配 的身份哈希继承；P#### 序号不参与 join。'
                  '身份变更按新商品自动轻量分类后直接放行（2026-12-11 全量开放口径）；'
                  '同品牌+品名多条且无法判定身份的歧义商品仍进「待核对」（识别问题，盲目启用会混入错误价格）。',
        'by_sku_key': bridge['sku_key'],
        'legacy_brandname_bridge': bridge['legacy_brandname'],
        'new': bridge['new'],
        'identity_changed': bridge['identity_changed'],
        'ambiguous': bridge['ambiguous'],
        'identity_changed_items': identity_changed[:20],
        'ambiguous_items': ambiguous[:20],
    }
    data = {
        'schema_version': 2,
        'generated_at': datetime.now().astimezone().isoformat(timespec='seconds'),
        'identity_fields': list(sku_identity.IDENTITY_FIELDS),
        'identity_policy': bridge_report['policy'],
        'source_pool': str(Path(pool_path).resolve()),
        'source_pool_mtime': datetime.fromtimestamp(Path(pool_path).stat().st_mtime).astimezone().isoformat(timespec='seconds'),
        'status_meanings': {k: STATUS_LABELS[k] for k in STATUSES},
        # 2026-12-11 全量开放口径：白名单状态一律「已放行」，不再有未放行概念。
        'whitelist_meanings': ({'已放行': '白名单全量开放（%s 用户拍板 open_all=true）：所有品牌放行，'
                                        '品牌知名度 S/A/B 仅用于排序' % OPEN_ALL_DATE,
                                '未放行': '（旧口径已停用）'}
                               if brands_open_all() else
                               {'已放行': '品牌在当前白名单内', '未放行': '品牌不在当前白名单，暂停参与'}),
        'records': records,
        'brand_summary': summarize_brands(rows, records),
        'auto_status_migrated': auto_migrated,
        'bridge_report': bridge_report,
    }
    # 2026-12-08：同品类聚在一起，品类内按【独家+入仓】→【仅独家】→其他，
    # 档内先品牌知名度、同品牌再性价比。排序写进 sort_rank，活跃池沿用同一顺序。
    catalog_sort.sort_catalog(data, rows)
    # 2026-12-08 用户明确：同条码只留一个产品。排序后去重，再重编 sort_rank。
    _, dedup_report = dedup_by_barcode(data)
    data['brand_summary'] = summarize_brands(rows, data['records'])
    # 2026-12-12：细粒度场景标签是可重算的检索字段，刷新目录时按最新 30 场景模板全量重打，
    # 不随人工状态继承，也不影响 primary_scene / scene_tags / scene cluster 判定。
    fine_scene.apply_catalog(data)
    validate_catalog(data)
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    json_path = out_dir / 'pool_catalog.json'
    json_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
    if write_xlsx:
        xlsx_path = out_dir / '主选品目录草案.xlsx'
        export_xlsx(data, xlsx_path)
    counts = collections.Counter(r['status'] for r in data['records'])
    auto_counts = collections.Counter(r['auto_status'] for r in data['records'])
    print('目录商品：%d｜唯一身份：%d｜唯一编号：%d｜唯一条码：%d' % (
        len(data['records']), len({r['sku_key'] for r in data['records']}),
        len({r['pid'] for r in data['records']}),
        len({r['barcode'] for r in data['records'] if norm_barcode(r.get('barcode')) != '/'})))
    print('条码去重：%d 组重复，移除 %d 条（保留启用且目录优先级最高者；占位条码不全并）' % (
        dedup_report['duplicate_groups'], dedup_report['removed_count']))
    print('身份对齐：稳定身份 %d｜旧版唯一匹配 %d｜新商品 %d｜身份变更 %d｜歧义 %d' % (
        bridge['sku_key'], bridge['legacy_brandname'], bridge['new'],
        bridge['identity_changed'], bridge['ambiguous']))
    print('当前状态：' + '｜'.join('%s %d' % (STATUS_LABELS[k], counts[k]) for k in STATUSES))
    print('自动判定：' + '｜'.join('%s %d' % (STATUS_LABELS[k], auto_counts[k]) for k in STATUSES))
    print('纯自动状态随最新价册迁移：%d 条；人工状态与管理备注保留' % auto_migrated)
    if identity_changed:
        print('[提示] 身份变更（规格/内配被改，按新商品自动分类后直接放行，2026-12-11 全量开放口径）：' + '；'.join(
            '%s %s' % (x['old_pid'], x['name'][:20]) for x in identity_changed[:5]))
    if ambiguous:
        print('[警告] 同品牌+品名多条且无法判定身份，全部按新商品待核对：' + '；'.join(
            x['name'][:20] for x in ambiguous[:5]))
    print('产出：%s' % json_path)
    return data


def _display_len(text):
    return sum(2 if ord(c) > 0x2E80 else 1 for c in str(text))


def _row_height(ws, row_cells, minimum=30.0, cap=409.0):
    """按每行最长单元格估算行高，避免长备注/分类依据被截断。"""
    need = 1
    for cell in row_cells:
        text = str(cell.value or '')
        if not text.strip():
            continue
        usable = max(4.0, (ws.column_dimensions[cell.column_letter].width or 8.43) - 1.0)
        lines = sum(max(1, int(-(-_display_len(seg) // usable))) for seg in text.split('\n'))
        need = max(need, lines)
    return max(minimum, min(cap, need * 15.0 + 8.0))


def export_xlsx(data, path):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.worksheet.table import Table, TableStyleInfo
    from openpyxl.formatting.rule import FormulaRule

    wb = Workbook()
    ws = wb.active
    ws.title = '主选品目录'
    ws.append(HEADERS)
    fills = {
        'active': 'E2F0D9',
        'paused': 'FFF2CC',
        'excluded': 'F4CCCC',
        'review': 'D9EAF7',
    }
    for rec in data['records']:
        ws.append([
            rec['pid'], rec['brand'], rec['name'], STATUS_LABELS[rec['status']],
            STATUS_LABELS[rec['auto_status']], rec['status_reason'], rec['scene_tags'],
            rec['nature'], rec['priority_tags'], rec['src'], rec['sheet'], rec['row'], rec['note'],
            rec['whitelist_status'], rec['whitelist_reason'], rec['brand_tier'], rec['gift_pack'],
            rec.get('product_category') or '/', rec.get('primary_scene') or '/',
            rec.get('fine_primary_scene') or '/', rec.get('fine_scene_tags') or '/',
            rec.get('inner_natures') or '/', rec.get('classification_basis') or '/',
            rec.get('classification_confidence') or '/', rec.get('review_status') or '/',
            rec.get('inner') or '/', rec.get('original_class') or '/',
            rec.get('sku_key') or '/', rec.get('spec') or '/',
            rec.get('barcode') or '/',
            rec.get('shanghai_brand') or '/', rec.get('pinshanghai') or '/',
            rec.get('expo_brand') or '/',
        ])
    # 「内配」列放宽到 120：生鲜礼盒的内配常常几十行，窄列会把行高顶到 Excel 409.5 上限之外。
    widths = [12, 18, 48, 12, 12, 38, 22, 18, 24, 11, 22, 11, 30, 12, 56, 12, 10,
              20, 16, 16, 48, 28, 56, 12, 16, 120, 20, 20, 28, 20, 12, 20, 20]
    for idx, width in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(1, idx).column_letter].width = width
    for cell in ws[1]:
        cell.font = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='44546A')
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.row_dimensions[1].height = 30
    for row in ws.iter_rows(min_row=2):
        ws.row_dimensions[row[0].row].height = _row_height(ws, row)
        for cell in row:
            cell.font = Font(name='微软雅黑', size=10)
            cell.alignment = Alignment(vertical='center', wrap_text=True)
    for status, color in fills.items():
        ws.conditional_formatting.add(
            'D2:D%d' % ws.max_row,
            FormulaRule(formula=['$D2="%s"' % STATUS_LABELS[status]],
                        fill=PatternFill('solid', fgColor=color)))
    ws.freeze_panes = 'D2'
    ws.sheet_view.zoomScale = 85
    last_col = ws.cell(1, len(HEADERS)).column_letter
    table = Table(displayName='PoolCatalog', ref='A1:%s%d' % (last_col, ws.max_row))
    table.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
    ws.add_table(table)
    ws.auto_filter.ref = 'A1:%s%d' % (last_col, ws.max_row)
    ws.print_title_rows = '1:1'
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    brand_ws = wb.create_sheet('品牌白名单')
    brand_ws.append(BRAND_HEADERS)
    for item in data.get('brand_summary') or []:
        brand_ws.append([
            item['brand'], item['sku'], item['src_a'], item['src_b'], item['gift'], item['dual'], item['exclusive'],
            item['whitelist_status'], item['whitelist_reason'], item['policy_sources'], item['brand_tier'],
            item['active'], item['paused'], item['review'], item['excluded'],
            item.get('shanghai_brand') or '/', item.get('pinshanghai') or '/',
            item.get('expo_brand') or '/',
        ])
    brand_widths = [24, 10, 10, 10, 10, 10, 10, 12, 64, 56, 12, 10, 10, 10, 12, 12, 20, 20]
    for idx, width in enumerate(brand_widths, 1):
        brand_ws.column_dimensions[brand_ws.cell(1, idx).column_letter].width = width
    for cell in brand_ws[1]:
        cell.font = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='44546A')
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    brand_ws.row_dimensions[1].height = 30
    for row in brand_ws.iter_rows(min_row=2):
        brand_ws.row_dimensions[row[0].row].height = _row_height(brand_ws, row)
        for cell in row:
            cell.font = Font(name='微软雅黑', size=10)
            cell.alignment = Alignment(vertical='center', wrap_text=True)
    for status, color in {'已放行': 'E2F0D9', '未放行': 'FFF2CC'}.items():
        brand_ws.conditional_formatting.add(
            'H2:H%d' % brand_ws.max_row,
            FormulaRule(formula=['$H2="%s"' % status], fill=PatternFill('solid', fgColor=color)))
    brand_ws.freeze_panes = 'B2'
    brand_ws.sheet_view.zoomScale = 85
    brand_last_col = brand_ws.cell(1, len(BRAND_HEADERS)).column_letter
    brand_table = Table(displayName='BrandWhitelist', ref='A1:%s%d' % (brand_last_col, brand_ws.max_row))
    brand_table.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
    brand_ws.add_table(brand_table)
    brand_ws.auto_filter.ref = 'A1:%s%d' % (brand_last_col, brand_ws.max_row)
    brand_ws.print_title_rows = '1:1'

    info = wb.create_sheet('目录说明')
    info.append(['项目', '说明'])
    info_rows = [
        ['用途', '统一查找和维护选品范围；价格、规格、图片仍回原价册查看。'],
        ['生成时间', data.get('generated_at') or '/'],
        ['来源产品池', data.get('source_pool') or '/'],
        ['商品总数', len(data.get('records') or [])],
        ['品牌字段数', len(data.get('brand_summary') or [])],
        ['A/B册计数口径', '来源为A+B的跨册商品同时计入A册与B册款数，因此两册款数合计可能比唯一SKU多1。'],
        ['白名单已放行', sum(r.get('whitelist_status') == '已放行' for r in data.get('records') or [])],
        ['白名单未放行', sum(r.get('whitelist_status') == '未放行' for r in data.get('records') or [])],
        ['白名单依据', 'allow_recognized（全国知名/区域老字号/用户放行特色品牌）、allow_house（自家主推）、shanghai（上海本地品牌）三组取并集；所有含【独家】产品的品牌全部放行。放行不等于提高S/A/B等级，未评级保留。'],
        ['品牌标签（三列）', '「上海品牌」「品上海」「进博会品牌」是按品牌自动计算的只读标签，联名品牌拆开逐段判定，任一段命中即打标；手工改这三列会被资料库值覆盖。要改标签先改资料库再刷新目录。'],
        ['上海品牌', '是 = 品牌主体注册地或总部/主要经营地长期在上海；否 = 已联网核查为外地品牌；/ = 资料库未登记。上海品牌在外地代工仍算上海品牌。'],
        ['品上海', '取价册「产品目录」页品牌介绍里的营销标注：品上海（A册）/品上海（B册）/品上海（A/B册）；未标或资料库未登记填 /。目录页标注不等于工商归属，也不保证全面。'],
        ['进博会品牌', '参展商 = 联网核查确认的参展商；采购商/随展团展品/无记录已按 2026-12-10 严口径停用，一律归 /；/ = 未登记或非参展商。资料源为 assets/expo.brands.json。'],
        ['本次白名单更新', '2026-12-05按最新A/B两册扩大白名单：60个品牌字段含【独家】（383个独家SKU、257个双标签SKU），补齐诸记、泰那兰、邻家饭香3个遗漏品牌；另补入庄永大、放怀楼、林源春、立家、贝师傅、旺家福、羌源情、福花8个地方特色/线下老店品牌，共新增11个，allow_recognized 99→110。'],
        ['特色品牌依据', '逐品牌放行类别、理由和公开来源见技能 assets/brand_whitelist_2026_12_05.json；本表“白名单依据”列已写入对应品牌。'],
        ['白名单全量开放', '2026-12-11 用户拍板：所有品牌放行（selection.json brands.open_all=true），'
                        '品牌知名度 S/A/B 评级与四档优先仅用于排序，不再是准入门槛；只有 stoplist 停用清单'
                        '与售罄下架（价册备注，代码硬过滤）会停用商品。'],
        ['stoplist 停用清单', '要停用某产品：把品牌名（整词匹配）或品名关键词（子串匹配）加进技能 assets/stoplist.json '
                           '的 names 数组，下次刷新/重建目录时命中商品自动置为「暂停」，状态说明=「用户通知停用（stoplist）」；'
                           '清空数组即可全部恢复。售罄/下架仍由价册备注硬过滤，不用写进这里。'],
        ['启用', '允许进入当次候选池；仍须通过场景、品牌、倍率等原有规则。'],
        ['暂停', '暂时不参与，可随时恢复。'],
        ['长期排除', '默认不参与；售罄下架商品即使手工改为启用也会被代码拦截。'],
        ['待核对', '价格、倍率或资料需要确认，暂不参与。'],
        ['自动判定', '按最新价册重算的结果；不要手工修改这一列。'],
        ['管理备注', '填写暂停、排除或启用的原因；无内容填 /。'],
        ['稳定身份', '「稳定身份」= 品牌+品名+规格+内配的内容哈希，是目录与价册对齐的唯一依据；'
                     '商品编号 P#### 只是展示序号，在线价册插删行后会漂移，禁止用来对商品。'],
        ['条形码', BARCODE_RULE + ' 本列为只读字段，手改不会写回目录。'],
        ['产品排序规则', catalog_sort.SORT_RULE],
        ['排序版本', catalog_sort.SORT_VERSION + '（2026-12-08，默认已开；从上到下取商品即为优先级）'],
        ['来源定位', '按来源价册、来源工作表、来源行号回原价册定位商品；行号会随插行变化，只作参考。'],
        ['价册更新', '每次出方案前流水线自动用当前价册刷新会话目录；身份没变才继承人工状态和分类，'
                     '新商品与规格/内配变更的商品自动轻量分类后直接放行（2026-12-11 全量开放口径）；'
                     '同品牌+品名多条歧义的商品进「待核对」，不会错套旧分类。'],
        ['回导', '在金山文档编辑本表后下载为 xlsx，再运行 pool_catalog.py import-xlsx 回导状态；'
                 '回导会核对「稳定身份」，不匹配直接中止。'],
        ['超长内配', '「内配」保留价册原文。少数生鲜礼盒的内配有 40+ 条换行，超过 Excel 单行 409.5 磅的高度上限，'
                     '已顶格设置，完整内容请点单元格在编辑栏查看；通用表格质检会提示这类行，是 Excel 物理限制，不改动原文。'],
        ['占位符', '表中 / = 该项无内容，不代表 0 或免费。'],
    ]
    for row in info_rows:
        info.append(row)
    counts = collections.Counter(r['status'] for r in data.get('records') or [])
    for status in STATUSES:
        info.append(['状态统计·' + STATUS_LABELS[status], counts[status]])
    info.column_dimensions['A'].width = 24
    info.column_dimensions['B'].width = 100
    for row in info.iter_rows():
        info.row_dimensions[row[0].row].height = _row_height(info, row, minimum=30.0)
        for cell in row:
            cell.font = Font(name='微软雅黑', size=11)
            cell.alignment = Alignment(vertical='center', wrap_text=True)
    for cell in info[1]:
        cell.font = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='44546A')
    info.freeze_panes = 'A2'
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def import_xlsx(xlsx_path, catalog_path, out_path):
    from openpyxl import load_workbook
    data = load_catalog(catalog_path)
    wb = load_workbook(xlsx_path, read_only=True, data_only=True)
    if '主选品目录' in wb.sheetnames:
        ws = wb['主选品目录']
    else:
        ws = wb.active
    values = ws.iter_rows(values_only=True)
    headers = [str(x or '').strip() for x in next(values)]
    missing = [x for x in ('商品编号', '品牌', '品名', '目录状态', '管理备注') if x not in headers]
    if missing:
        raise ValueError('目录表缺少列：' + '、'.join(missing))
    idx = {h: headers.index(h) for h in headers if h}
    is_v2 = int(data.get('schema_version') or 1) >= 2
    if is_v2 and '稳定身份' not in headers:
        raise ValueError('回导表缺少【稳定身份】列：请用最新版《主选品目录草案》重新编辑，'
                         '旧表按 P 序号回导会把状态写到别的商品上')
    by_pid = {str(r['pid']): r for r in data['records']}
    reverse_labels = {v: k for k, v in STATUS_LABELS.items()}
    changed = 0
    tag_overrides = 0
    barcode_overrides = 0
    seen = set()
    for line_no, values_row in enumerate(values, 2):
        if not any(v not in (None, '') for v in values_row):
            continue
        pid = str(values_row[idx['商品编号']] or '').strip()
        if pid not in by_pid:
            raise ValueError('第%d行商品编号不在原目录中：%s' % (line_no, pid or '/'))
        if pid in seen:
            raise ValueError('第%d行商品编号重复：%s' % (line_no, pid))
        seen.add(pid)
        rec = by_pid[pid]
        brand = str(values_row[idx['品牌']] or '').strip()
        name = str(values_row[idx['品名']] or '').strip()
        if _norm_brand(brand) != _norm_brand(rec['brand']) or name != rec['name']:
            raise ValueError('第%d行商品身份不匹配：%s' % (line_no, pid))
        if is_v2:
            sku = str(values_row[idx['稳定身份']] or '').strip()
            if sku != str(rec.get('sku_key') or ''):
                raise ValueError('第%d行稳定身份不匹配：%s → %s（该表不是这份目录导出的，'
                                 '或价册更新后行序变了；请先刷新目录再回导）' %
                                 (line_no, pid, sku or '/'))
            if '规格' in headers:
                spec = str(values_row[idx['规格']] or '').strip()
                if spec and sku_identity.norm_spec(spec) != sku_identity.norm_spec(rec.get('spec')):
                    raise ValueError('第%d行规格与稳定身份不符：%s（规格改动要重新分类，不要直接回导）' %
                                     (line_no, pid))
        label = str(values_row[idx['目录状态']] or '').strip()
        status = reverse_labels.get(label, label)
        if status not in STATUSES:
            raise ValueError('第%d行目录状态无效：%s' % (line_no, label or '/'))
        note = str(values_row[idx['管理备注']] if values_row[idx['管理备注']] is not None else '/').strip() or '/'
        if status != rec['status'] or note != rec['note']:
            changed += 1
        rec['status'] = status
        rec['note'] = note
        # 条形码是只读字段：同条码去重后以目录为准，表内手改一律不写回。
        if '条形码' in idx:
            if norm_barcode(values_row[idx['条形码']]) != norm_barcode(rec.get('barcode')):
                barcode_overrides += 1
        # 品牌标签是自动字段：表内的手改不写回目录，统一按资料库重算并披露。
        for field, header in brand_tags.HEADERS.items():
            if header not in idx:
                continue
            expected = str(rec.get(field) or brand_tags.EMPTY)
            actual = str(values_row[idx[header]] or '').strip() or brand_tags.EMPTY
            if actual != expected:
                tag_overrides += 1
                rec[field] = expected
    wb.close()
    missing_pids = set(by_pid) - seen
    if missing_pids:
        raise ValueError('回导表缺少%d个商品，禁止用不完整目录覆盖：%s' %
                         (len(missing_pids), '、'.join(sorted(missing_pids)[:10])))
    catalog_sort.sort_catalog(data)
    validate_catalog(data)
    data['imported_at'] = datetime.now().astimezone().isoformat(timespec='seconds')
    data['imported_from'] = str(Path(xlsx_path).resolve())
    out_path = Path(out_path)
    out_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
    print('回导完成：%d条，状态/备注变化%d条；缺少商品0条' % (len(seen), changed))
    print('品牌标签列：%d 格手改已按资料库重算（上海品牌/品上海/进博会品牌为只读自动字段）' % tag_overrides)
    print('条形码列：%d 格手改已按目录去重结果重算（只读字段）' % barcode_overrides)
    print('当前状态：' + '｜'.join('%s %d' % (STATUS_LABELS[k], sum(r['status'] == k for r in data['records'])) for k in STATUSES))
    print('产出：%s' % out_path)


def apply_catalog(pool_path, catalog_path, out_path, report_path=''):
    rows = read_jsonl(pool_path)
    data = load_catalog(catalog_path)
    validate_catalog(data)
    if int(data.get('schema_version') or 1) < 2:
        raise ValueError('目录是旧版（按 P#### 序号对齐），在线价册更新后会错配商品，禁止用于选品。'
                         '先运行：python scripts/pool_catalog.py refresh --pool <products.jsonl> '
                         '--base-catalog <旧目录> --out <新目录>')
    records = {str(r.get('sku_key') or ''): r for r in data['records']}
    dedup_skus = {str(x.get('removed_sku_key') or '') for x in
                  ((data.get('barcode_dedup') or {}).get('removed_items') or [])}
    active, reasons = [], collections.Counter()
    unmatched = []
    for row in rows:
        sku = sku_identity.resolve_key(row)
        pid = str(row.get('_pid') or '')
        rec = records.get(sku)
        if not rec:
            if sku in dedup_skus:
                reasons['同条码去重过滤'] += 1
            else:
                reasons['目录未登记/身份已变更'] += 1
                unmatched.append({'pid': pid, 'sku_key': sku,
                                  'label': sku_identity.identity_label(row)})
            continue
        if not sku_identity.same_identity(rec, row, strict=True):
            raise ValueError('目录与产品池身份不一致（价册已改但目录未刷新）：%s｜%s' %
                             (sku, sku_identity.identity_label(row)))
        if any(word in str(row.get('备注') or '') for word in SOLDOUT_WORDS):
            reasons['售罄下架硬排除'] += 1
            continue
        if rec['status'] != 'active':
            reasons[STATUS_LABELS[rec['status']]] += 1
            continue
        catalog_runtime.validate_classification(rec)
        row = catalog_runtime.inject_classification(row, rec)
        row['_catalog_status'] = 'active'
        row['_catalog_sku_key'] = sku
        row['_catalog_pid'] = str(rec.get('pid') or pid)
        row['_catalog_note'] = rec['note']
        row['_catalog_tags'] = rec['priority_tags']
        # 2026-12-08 主品目录排序：候选/挑选同序使用，从前到后即优先级顺序。
        row['_catalog_sort_rank'] = int(rec.get('sort_rank') or 10 ** 9)
        row['_catalog_sort_group'] = str(rec.get('sort_group') or '/')
        row['_catalog_exclusive_tag'] = str(rec.get('exclusive_tag') or '/')
        row['_catalog_warehouse_tag'] = str(rec.get('warehouse_tag') or '/')
        row['_catalog_value_ratio'] = catalog_sort._num(rec.get('value_ratio'))
        brand_tag_values = brand_tags.tags_for_row(row)
        for field, header in brand_tags.HEADERS.items():
            # 规则里可直接写「上海品牌 = 是」「品上海 含 A册」「进博会品牌 = 参展商」。
            row[header] = str(rec.get(field) or brand_tag_values[field])
        row['_catalog_brand_tags'] = {f: row[brand_tags.HEADERS[f]] for f in brand_tags.FIELDS}
        active.append(row)
        reasons['启用'] += 1
    active.sort(key=lambda r: (int(r.get('_catalog_sort_rank') or 10 ** 9),
                               str(r.get('_pid') or '')))
    write_jsonl(out_path, active)
    print('产品池：%d → 活跃池：%d（按稳定身份对齐，不是按 P 序号）' % (len(rows), len(active)))
    print('过滤统计：' + '｜'.join('%s %d' % x for x in reasons.most_common()))
    if unmatched:
        print('[提示] 未登记/身份变更 %d 件，示例：%s' % (
            len(unmatched), '；'.join('%s %s' % (x['pid'], x['label'][:46]) for x in unmatched[:5])))
    report = {
        'catalog': str(Path(catalog_path).resolve()),
        'pool': str(Path(pool_path).resolve()),
        'pool_rows': len(rows), 'active_rows': len(active),
        'reasons': dict(reasons), 'unmatched': unmatched[:200],
        'catalog_sort': {
            'version': data.get('catalog_sort_version') or '/',
            'rule': data.get('catalog_sort_rule') or '/',
            'groups': dict(collections.Counter(
                str(r.get('_catalog_sort_group') or '/') for r in active)),
        },
    }
    rp = Path(report_path) if report_path else Path(str(out_path) + '.report.json')
    rp.parent.mkdir(parents=True, exist_ok=True)
    rp.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    print('产出：%s' % Path(out_path).resolve())
    print('对齐报告：%s' % rp)
    return active


def writeback_baseline(session_catalog_path, base_catalog='', xlsx_path=''):
    """显式 --update-baseline：把校验通过的会话目录原子写回内置基准（JSON + xlsx）。

    - 不自动触发：只有显式调用本函数才写回；run_pipeline 日常刷新只生成会话目录、基准不动。
    - 写回前 validate_catalog 全过（QC 由编排保证）；原子写 .tmp→rename；留 .bak_刷新回写_时间戳。
    - 打印新旧 sku_key 差集（新增/移除）。
    - JSON 与工作簿 xlsx 同步写回；xlsx 用现成 export_xlsx（保留样式/行高/冻结/筛选/条形码只读列），不简单重写。
    """
    base = Path(base_catalog).expanduser().resolve() if base_catalog else Path(catalog_runtime.DEFAULT_CATALOG).resolve()
    if not base.exists():
        raise FileNotFoundError('基准目录不存在：%s' % base)
    data = load_catalog(session_catalog_path)   # 会话目录已在 build_catalog 内 validate 过；再验一次更稳
    validate_catalog(data)
    old_skus = {str(r.get('sku_key')) for r in load_catalog(base).get('records') or []}
    new_skus = {str(r.get('sku_key')) for r in data.get('records') or []}
    added, removed = sorted(new_skus - old_skus), sorted(old_skus - new_skus)
    ts = datetime.now().strftime('%Y%m%d_%H%M%S')

    def _atomic_write(path, payload_bytes, backup_tag):
        path = Path(path)
        if path.exists():
            bak = path.with_name(path.name + '.bak_%s_%s' % (backup_tag, ts))
            shutil.copy2(path, bak)
            print('  备份：%s' % bak)
        tmp = path.with_name('.' + path.name + '.tmp_%d' % os.getpid())
        tmp.write_bytes(payload_bytes)
        os.replace(str(tmp), str(path))

    json_bytes = (json.dumps(data, ensure_ascii=False, indent=2) + '\n').encode('utf-8')
    _atomic_write(base, json_bytes, '刷新回写')
    print('基准目录已写回：%s' % base)

    # xlsx 同步写回：先生成到内存临时路径，再原子替换（export_xlsx 用现成样式逻辑，不简单重写）
    if xlsx_path:
        xp = Path(xlsx_path).expanduser().resolve()
    else:
        # 默认基准工作簿：与内置目录同目录的品牌标签版
        xp = base.parent / '主选品目录（2026-12-06品牌标签版）.xlsx'
    if xp.exists() or xp.parent.exists():
        xb = xp.with_name('.' + xp.name + '.gen_%d.xlsx' % os.getpid())
        export_xlsx(data, xb)
        _atomic_write(xp, xb.read_bytes(), '刷新回写')
        xb.unlink(missing_ok=True)
        print('基准目录表已写回：%s（样式/行高/冻结/筛选/条形码只读列由 export_xlsx 保留）' % xp)

    print('sku_key 差集：新增 %d｜移除 %d' % (len(added), len(removed)))
    if added:
        print('  新增 sku_key（前 10）：%s' % '、'.join(added[:10]))
    if removed:
        print('  移除 sku_key（前 10）：%s' % '、'.join(removed[:10]))
    return {
        'base_catalog': str(base), 'xlsx': str(xp), 'added': added, 'removed': removed,
        'records': len(data.get('records') or []), 'backup_ts': ts,
    }


def refresh_catalog(pool_path, base_catalog='', out_path='', report_path='', update_baseline=False, xlsx_path=''):
    """按当前价册提取出的产品池生成「本次会话目录」。

    人工暂停、管理备注、复核过的分类只按稳定身份继承；价册插删行、规格/内配改动、
    一对多歧义都不会把旧状态错套到别的商品上。生成的会话目录供当次流水线全程使用，
    内置目录保持不动，除非用户显式 --update-baseline。
    """
    base = Path(base_catalog).expanduser() if base_catalog else Path(catalog_runtime.DEFAULT_CATALOG)
    base = base.resolve()
    if not base.exists():
        raise FileNotFoundError('基准目录不存在：%s' % base)
    out = Path(out_path).expanduser().resolve() if out_path else Path('build/catalog_current.json').resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    # 2026-12-11 兜底：--out 直接指到内置基准时，先留时间戳备份再覆盖（历史上曾无声覆盖一次）
    try:
        from baseline_guard import backup_if_baseline
        backup_if_baseline(out, tag='导出覆盖')
    except Exception as exc:
        raise RuntimeError('基准目录备份失败，已中止写入（不允许无声覆盖）：%s' % exc)
    tmp = out.parent / ('.catalog_refresh_%d' % os.getpid())
    try:
        data = build_catalog(pool_path, tmp, str(base), write_xlsx=False)
        shutil.copy2(tmp / 'pool_catalog.json', out)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    bridge = data.get('bridge_report') or {}
    counts = collections.Counter(r['status'] for r in data['records'])
    report = {
        'generated_at': datetime.now().astimezone().isoformat(timespec='seconds'),
        'base_catalog': str(base),
        'session_catalog': str(out),
        'source_pool': str(Path(pool_path).resolve()),
        'source_pool_mtime': datetime.fromtimestamp(Path(pool_path).stat().st_mtime).astimezone().isoformat(timespec='seconds'),
        'online_document_modified': bool(bridge.get('new') or bridge.get('identity_changed') or
                                         bridge.get('ambiguous')),
        'bridge': bridge,
        'status_counts': {k: counts[k] for k in STATUSES},
        'active_count': counts['active'],
        'barcode_dedup': {
            'version': (data.get('barcode_dedup') or {}).get('version') or '/',
            'duplicate_groups': (data.get('barcode_dedup') or {}).get('duplicate_groups', 0),
            'removed_count': (data.get('barcode_dedup') or {}).get('removed_count', 0),
            'removed_items': ((data.get('barcode_dedup') or {}).get('removed_items') or [])[:20],
        },
        'policy': '本次目录基于当前价册重建；身份未变的商品继承人工状态与分类，'
                  '新商品/身份变更商品自动轻量分类后直接放行（2026-12-11 全量开放口径），'
                  '同品牌+品名歧义商品进「待核对」；同产品条码只保留一个产品。',
    }
    rp = Path(report_path).resolve() if report_path else out.with_name('catalog_refresh.json')
    rp.parent.mkdir(parents=True, exist_ok=True)

    # 显式 --update-baseline：QC 由编排保证全过；这里写回前再 validate 一次，原子写 + 留备份 + 打印 sku_key 差集。
    writeback = None
    if update_baseline:
        print('[update-baseline] 显式写回内置基准（JSON + xlsx）...')
        writeback = writeback_baseline(str(out), base_catalog=str(base), xlsx_path=xlsx_path)

    rp.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    print('价册变更：新商品 %d｜身份变更 %d｜一对多歧义 %d｜稳定身份沿用 %d' % (
        bridge.get('new', 0), bridge.get('identity_changed', 0),
        bridge.get('ambiguous', 0), bridge.get('by_sku_key', 0)))
    print('条码去重：%d 组重复，移除 %d 条（同条码只留一个产品）' % (
        report['barcode_dedup']['duplicate_groups'], report['barcode_dedup']['removed_count']))
    print('会话目录：%s' % out)
    print('刷新报告：%s' % rp)
    if writeback:
        report['baseline_writeback'] = writeback
        rp.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    return out, report


def upgrade_tags(catalog_path, out_path='', xlsx_path=''):
    """给已有目录补三个品牌标签字段，不动状态、备注、身份与分类。"""
    src = Path(catalog_path).resolve()
    if not src.exists():
        raise FileNotFoundError('目录不存在：%s' % src)
    data = load_catalog(src)
    # 2026-12-10 品牌标签口径修正（双钱证伪、进博会联名不继承）：
    # 判定规则变了就不能只给缺失字段补算——旧标签会与 validate_catalog 第402-406行
    # 按资料库复算的硬校验冲突。这里对 records 与 brand_summary 统一走 tags_for_brand
    # 无条件重算（不用 tags_for_row，避免入口分叉），其余字段一概不碰。
    # 2026-12-10 严口径：仅参展商计入 expo_brand（采购商/随展团展品/无记录一律 /）。
    forced_records = data.get('records') or []
    forced_summary = data.get('brand_summary') or []
    changed = 0
    shuangqian_n = 0
    guanzhan_n = 0
    for bucket in (forced_records, forced_summary):
        for rec in bucket:
            brand = rec.get('brand')
            before = tuple(rec.get(f) for f in brand_tags.FIELDS)
            rec.update(brand_tags.tags_for_brand(brand))
            after = tuple(rec.get(f) for f in brand_tags.FIELDS)
            if before != after:
                changed += 1
                nb = ''.join(str(brand or '').split()).replace('×', 'x')
                if nb == '双钱':
                    shuangqian_n += 1
                elif nb == '官栈x国药':
                    guanzhan_n += 1
    data['brand_tags_version'] = '2026-12-10.2'
    catalog_sort.sort_catalog(data)
    validate_catalog(data)
    dst = Path(out_path).resolve() if out_path else src
    if dst == src:
        backup = src.with_name(src.name + '.bak_品牌标签_' + datetime.now().strftime('%Y%m%d_%H%M%S'))
        shutil.copy2(src, backup)
        print('原目录备份：%s' % backup)
    dst.parent.mkdir(parents=True, exist_ok=True)
    dst.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
    if xlsx_path:
        export_xlsx(data, xlsx_path)
        print('品牌标签版目录表：%s' % Path(xlsx_path).resolve())
    counts = {f: sum(r.get(f) not in (None, '', '/') for r in data['records'])
              for f in brand_tags.FIELDS}
    print('品牌标签升级：%d 条记录｜' % len(data['records']) +
          '｜'.join('%s 有标签 %d' % (brand_tags.HEADERS[f], counts[f]) for f in brand_tags.FIELDS))
    print('强制重算 records %d 条 / brand_summary %d 条，实际改写 %d 条（双钱 %d 条、官栈×国药 %d 条）' % (
        len(forced_records), len(forced_summary), changed, shuangqian_n, guanzhan_n))
    print('产出：%s' % dst)
    return data


def dedup_existing(catalog_path, pool_path='', out_path='', xlsx_path=''):
    """对已有目录按产品条码去重：一次性清理旧目录，也可手动维护后重跑。"""
    src = Path(catalog_path).resolve()
    if not src.exists():
        raise FileNotFoundError('目录不存在：%s' % src)
    data = load_catalog(src)
    pool_by_sku = {}
    if pool_path:
        pool_by_sku = {str(r.get('_sku_key') or r.get('sku_key') or ''): r
                       for r in read_jsonl(pool_path)}
    filled = 0
    for rec in data.get('records') or []:
        pool_row = pool_by_sku.get(str(rec.get('sku_key') or ''))
        if pool_row is not None:
            barcode = norm_barcode(pool_row.get('条形码'))
        else:
            barcode = norm_barcode(rec.get('barcode'))
        if barcode != norm_barcode(rec.get('barcode')):
            filled += 1
        rec['barcode'] = barcode
    _, report = dedup_by_barcode(data)
    validate_catalog(data)
    dst = Path(out_path).resolve() if out_path else src
    if dst == src:
        backup = src.with_name(src.name + '.bak_dedup_' + datetime.now().strftime('%Y%m%d_%H%M%S'))
        shutil.copy2(src, backup)
        print('原目录备份：%s' % backup)
    dst.parent.mkdir(parents=True, exist_ok=True)
    dst.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
    if xlsx_path:
        export_xlsx(data, xlsx_path)
        print('目录表已同步：%s' % Path(xlsx_path).resolve())
    print('条码去重：%d 组重复，移除 %d 条；补齐/校正条码 %d 条；无有效条码保留 %d 条' % (
        report['duplicate_groups'], report['removed_count'], filled, report['no_barcode_kept']))
    print('去重样例：' + '；'.join(
        '%s→%s' % (x['removed_pid'], x['kept_pid']) for x in report['removed_items'][:8]))
    print('产出：%s' % dst)
    return data


def _light_classify_record(rec):
    """对目录记录按轻量分类补齐分类字段（与 auto_classify_new 同源现算）。

    目录 records 本身带 品名/原大类/内配，足够 nature_map/scene_cluster 现算；
    供 open-all 一次性开放通道使用，绕过「需复核不能启用」人工闸门（留痕）。
    """
    row = {'品名': rec.get('name'), '大类': rec.get('original_class'),
           '内配': rec.get('inner'), '备注': rec.get('note')}
    nature_key, _ = nature_map.nature_of(row)
    cluster_key, _ = scene_cluster.cluster_of(row)
    nature_label = nature_map.label_of(nature_key)
    scene_label = scene_cluster.label_of(cluster_key)
    rec['product_category'] = nature_label
    rec['nature'] = nature_label
    rec['inner_natures'] = nature_label
    rec['scene_tags'] = scene_label
    rec['primary_scene'] = scene_label
    rec['classification_basis'] = OPEN_ALL_BASIS
    rec['classification_confidence'] = '自动'
    rec['review_status'] = '自动通过'
    rec['classification_version'] = OPEN_ALL_VERSION
    return rec


def open_all_catalog(catalog_path, out_path='', xlsx_path='', pool_path=''):
    """一次性存量开放（2026-12-11 用户拍板「主选品目录全量开放」）。

    ① 所有待核对（review）→ active：复核状态统一「自动通过」、分类依据补
       「开放口径自动分类（用户 2026-12-11 拍板全量启用）」；缺分类字段的跑
       现有轻量分类逻辑补齐，不因「需复核不能启用」闸门卡住（该闸门代码保留，
       仅在人工逐条回导 xlsx 时生效；本批量开放通道绕过并留痕）。
    ② 所有暂停且状态说明=「品牌不在当前白名单，暂停参与」→ active，
       状态说明改「白名单全量开放（2026-12-11）自动恢复」。
    ③ 其他暂停（人工暂停）与长期排除（含售罄下架）保持原状不动。
    ④ 白名单状态全部置「已放行」。
    ⑤ stoplist.json 命中的置 paused（当前清单为空则无影响）。
    原地覆盖前先备份（.bak_全量开放_时间戳），并汇报各状态前后计数。
    """
    src = Path(catalog_path).resolve()
    if not src.exists():
        raise FileNotFoundError('目录不存在：%s' % src)
    data = load_catalog(src)
    counts_before = collections.Counter(r.get('status') for r in data.get('records') or [])
    pool_by_sku = {}
    if pool_path:
        pool_by_sku = {str(r.get('_sku_key') or r.get('sku_key') or sku_identity.resolve_key(r)): r
                       for r in read_jsonl(pool_path)}
    stats = collections.Counter()
    changed = []
    for rec in data.get('records') or []:
        synrow = pool_by_sku.get(str(rec.get('sku_key') or '')) or {
            '品牌': rec.get('brand'), '品名': rec.get('name'),
            '内配': rec.get('inner'), '备注': rec.get('note')}
        # ⑤ stoplist：无论原状态（长期排除除外，售罄下架硬过滤在 apply 层仍拦），命中即暂停
        if rec.get('status') != 'excluded' and stoplist_hit(synrow):
            rec['status'] = 'paused'
            rec['auto_status'] = 'paused'
            rec['status_reason'] = STOPLIST_REASON
            stats['stoplist_paused'] += 1
            changed.append(rec)
            continue
        # ① 待核对 → 启用；② 白名单暂停 → 恢复。两条启用路径共用同一道
        # 分类补齐 + 复核状态翻转（「需复核不能启用」闸门只在人工逐条回导时生效）。
        _to_active = None
        if rec.get('status') == 'review':
            _to_active = '全量开放（%s）自动启用（原待核对）' % OPEN_ALL_DATE
        elif (rec.get('status') == 'paused' and
              str(rec.get('status_reason') or '') == '品牌不在当前白名单，暂停参与'):
            _to_active = '白名单全量开放（%s）自动恢复' % OPEN_ALL_DATE
        if _to_active:
            need_fill = any(rec.get(key) in (None, '', '/')
                            for key in ('product_category', 'primary_scene', 'scene_tags',
                                        'nature', 'inner_natures'))
            if need_fill:
                _light_classify_record(rec)
            else:
                rec['review_status'] = '自动通过'
                basis = str(rec.get('classification_basis') or '/')
                if basis in ('/', ''):
                    rec['classification_basis'] = OPEN_ALL_BASIS
                elif OPEN_ALL_BASIS not in basis:
                    rec['classification_basis'] = basis + '；' + OPEN_ALL_BASIS
                if rec.get('classification_confidence') in (None, '', '/'):
                    rec['classification_confidence'] = '自动'
                if rec.get('classification_version') in (None, '', '/'):
                    rec['classification_version'] = OPEN_ALL_VERSION
            rec['status'] = 'active'
            rec['auto_status'] = 'active'
            rec['status_reason'] = _to_active
            stats['review_to_active' if str(rec.get('status_reason')).startswith('全量开放') else
                  'whitelist_paused_to_active'] += 1
            changed.append(rec)
            continue
    # ④ 白名单状态全部置「已放行」
    for rec in data.get('records') or []:
        if rec.get('whitelist_status') != '已放行':
            rec['whitelist_status'] = '已放行'
            rec['whitelist_reason'] = '白名单全量开放（%s 用户拍板 open_all=true）' % OPEN_ALL_DATE
    # 品牌汇总重算：优先用当前产品池，没有则由目录 records 合成
    if pool_by_sku:
        summary_rows = list(pool_by_sku.values())
    else:
        summary_rows = [{'品牌': r.get('brand'), '品名': r.get('name'), '备注': r.get('note'),
                         '_src': r.get('src'), '_brand_tier': r.get('brand_tier')}
                        for r in data.get('records') or []]
    data['brand_summary'] = summarize_brands(summary_rows, data.get('records') or [])
    catalog_sort.sort_catalog(data)
    validate_catalog(data)
    counts_after = collections.Counter(r.get('status') for r in data.get('records') or [])
    dst = Path(out_path).resolve() if out_path else src
    if dst == src:
        backup = src.with_name(src.name + '.bak_全量开放_' + datetime.now().strftime('%Y%m%d_%H%M%S'))
        shutil.copy2(src, backup)
        print('原目录备份：%s' % backup)
    dst.parent.mkdir(parents=True, exist_ok=True)
    dst.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
    if xlsx_path:
        export_xlsx(data, xlsx_path)
        print('目录表已同步：%s' % Path(xlsx_path).resolve())
    print('全量开放：%d 条记录' % len(data.get('records') or []))
    print('改动明细：待核对→启用 %d｜白名单暂停→恢复 %d｜stoplist 停用 %d' % (
        stats['review_to_active'], stats['whitelist_paused_to_active'], stats['stoplist_paused']))
    print('状态计数（改前 → 改后）：')
    for st in STATUSES:
        print('  %s：%d → %d' % (STATUS_LABELS[st], counts_before.get(st, 0), counts_after.get(st, 0)))
    print('白名单状态：已放行 %d/%d' % (
        sum(r.get('whitelist_status') == '已放行' for r in data.get('records') or []),
        len(data.get('records') or [])))
    print('产出：%s' % dst)
    return data


def main():
    ap = argparse.ArgumentParser(description='主选品目录管理')
    sub = ap.add_subparsers(dest='cmd', required=True)
    b = sub.add_parser('build', help='从产品池生成目录草案')
    b.add_argument('--pool', required=True)
    b.add_argument('--out-dir', default='build')
    b.add_argument('--base-catalog', default='', help='已有目录，保留人工状态与备注')
    i = sub.add_parser('import-xlsx', help='从编辑后的目录表回导状态与备注')
    i.add_argument('--xlsx', required=True)
    i.add_argument('--catalog', required=True)
    i.add_argument('--out', required=True)
    a = sub.add_parser('apply', help='按目录状态输出活跃产品池')
    a.add_argument('--pool', required=True)
    a.add_argument('--catalog', required=True)
    a.add_argument('--out', required=True)
    a.add_argument('--report', default='', help='身份对齐报告 JSON')
    r = sub.add_parser('refresh', help='价册更新后按当前产品池刷新会话目录（按身份继承人工状态）')
    r.add_argument('--pool', required=True)
    r.add_argument('--base-catalog', default='', help='基准目录，默认技能内置 pool_catalog.json')
    r.add_argument('--out', default='', help='会话目录输出，默认 build/catalog_current.json')
    r.add_argument('--report', default='', help='刷新报告输出，默认与会话目录同目录')
    r.add_argument('--update-baseline', action='store_true',
                   help='显式：把校验通过的会话目录原子写回内置基准 JSON + 工作簿（留备份、打印 sku_key 差集）；'
                        '不传则只刷新会话目录、基准不动。QC 全过由编排保证。')
    r.add_argument('--xlsx', default='', help='--update-baseline 时同步写回的目录工作簿路径，默认内置品牌标签版')
    u = sub.add_parser('upgrade-tags', help='给已有目录补上海品牌/品上海/进博会品牌三个标签字段')
    u.add_argument('--catalog', required=True, help='要升级的目录 JSON')
    u.add_argument('--out', default='', help='输出路径，默认原地覆盖并留备份')
    u.add_argument('--xlsx', default='', help='同时导出带三列的目录工作簿')
    d = sub.add_parser('dedup-existing', help='按产品条码去重：同条码只留一个产品（保留启用且优先级最高者）')
    d.add_argument('--catalog', required=True, help='要清理的目录 JSON')
    d.add_argument('--pool', default='', help='当前产品池 products.jsonl，用于补齐/校正条码列')
    d.add_argument('--out', default='', help='输出路径，默认原地覆盖并留备份')
    d.add_argument('--xlsx', default='', help='同步导出目录工作簿')
    oa = sub.add_parser('open-all', help='一次性存量开放（2026-12-11 拍板）：待核对/白名单暂停全部启用，白名单状态全置已放行')
    oa.add_argument('--catalog', required=True, help='要开放的目录 JSON')
    oa.add_argument('--out', default='', help='输出路径，默认原地覆盖并留备份')
    oa.add_argument('--xlsx', default='', help='同步导出目录工作簿')
    oa.add_argument('--pool', default='', help='当前产品池 products.jsonl，用于品牌汇总与分类取数（可选）')
    args = ap.parse_args()
    if args.cmd == 'build':
        build_catalog(args.pool, args.out_dir, args.base_catalog or None)
    elif args.cmd == 'import-xlsx':
        import_xlsx(args.xlsx, args.catalog, args.out)
    elif args.cmd == 'refresh':
        refresh_catalog(args.pool, args.base_catalog, args.out, args.report,
                        args.update_baseline, args.xlsx)
    elif args.cmd == 'upgrade-tags':
        upgrade_tags(args.catalog, args.out, args.xlsx)
    elif args.cmd == 'dedup-existing':
        dedup_existing(args.catalog, args.pool, args.out, args.xlsx)
    elif args.cmd == 'open-all':
        open_all_catalog(args.catalog, args.out, args.xlsx, args.pool)
    else:
        apply_catalog(args.pool, args.catalog, args.out, args.report)


if __name__ == '__main__':
    try:
        main()
    except Exception as exc:
        print('[中止] %s' % exc, file=sys.stderr)
        sys.exit(2)
