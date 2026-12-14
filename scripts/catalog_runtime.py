# -*- coding: utf-8 -*-
"""主选品目录运行时：默认路径、性质族键映射、分类字段注入。

目录是选品范围与分类的事实来源；价格、规格、图片仍取产品池。
所有函数只读本地文件，不访问在线金山文档。
"""
import json
from pathlib import Path

import nature_map
import scene_cluster

HERE = Path(__file__).resolve().parent
SKILL = HERE.parent
CATALOG_DIR = SKILL / 'assets' / 'catalog'
DEFAULT_CATALOG = CATALOG_DIR / 'pool_catalog.json'
CLASSIFICATION_FILE = CATALOG_DIR / 'catalog_reclassify.csv'
CATALOG_VERSION = '2026-12-08.1'

# 目录保存展示名；组合去重需要 nature.rules.json 的稳定键。
LABEL_TO_KEY = {
    '面粉/挂面': '面粉挂面',
    '杂粮/玉米': '杂粮玉米',
    '糖果/巧克力': '糖果巧克力',
    '糕点/饼干/烘焙面点': '烘焙面点',
    '饮料/果汁': '饮料',
    '茶叶/花草茶': '茶',
    '牛奶/乳制品': '乳制品',
    '水产/海味': '水产',
    '肉制品/卤味腊味': '肉制品',
    '菌菇/山珍干货': '食用菌干货',
    '冲调/粥羹糊': '冲调粥羹',
    '蔬菜/酱菜': '蔬菜酱菜',
    '糖/蜂蜜': '糖蜜',
    '水果生鲜': '水果生鲜',
    '综合食品礼盒': '综合食品礼盒',
    '粮油礼盒': '粮油礼盒',
}

PRIMARY_SCENE_CLUSTER = {
    '休闲零食': 'snack',
    '年货待客': 'snack',
    '下午茶': 'snack',
    '办公室福利': 'snack',
    '夜宵下酒': 'snack',
    '夜宵加餐': 'convenience',
    '早餐营养': 'breakfast',
    '厨房刚需': 'staple',
    '家庭囤货': 'staple',
    '家常料理': 'staple',
    '滋补养生': 'tonic',
    '便携': 'convenience',
    '礼赠': 'snack',
    '礼品赠答': 'snack',
}


def resolve_catalog(explicit='', rules=None, allow_default=True):
    """显式 --catalog > rules.catalog > 技能默认目录；--no-catalog 返回空。"""
    if explicit == '__off__':
        return None
    candidates = [explicit, str((rules or {}).get('catalog') or '')]
    if allow_default:
        candidates.append(str(DEFAULT_CATALOG))
    for value in candidates:
        if value:
            path = Path(value).expanduser()
            if not path.is_absolute():
                path = (Path.cwd() / path).resolve()
            if not path.exists():
                raise FileNotFoundError('主选品目录不存在：%s' % path)
            return path.resolve()
    return None


def nature_key(label):
    text = str(label or '').strip()
    if text in LABEL_TO_KEY:
        return LABEL_TO_KEY[text]
    cfg = nature_map.load()
    for family in cfg.get('families') or []:
        if text in (family['key'], family['label']):
            return family['key']
    return text


def catalog_cluster(rec):
    """目录主场景优先；特殊礼盒按已复核内配结果归簇。"""
    category = str(rec.get('product_category') or '')
    if category == '粮油调味礼盒':
        return 'staple', '主选品目录分类'
    if category == '山珍海味礼盒':
        return 'fresh', '主选品目录分类'
    primary = str(rec.get('primary_scene') or '')
    if primary in PRIMARY_SCENE_CLUSTER:
        return PRIMARY_SCENE_CLUSTER[primary], '主选品目录场景标签'
    key = nature_key(rec.get('nature'))
    cfg = scene_cluster.load()
    cluster = cfg['_by_nature'].get(key)
    return cluster or '', '主选品目录性质族'


def inject_classification(row, rec):
    """把目录分类写入产品行，供槽位匹配、性质族去重、场景簇和QC共同读取。"""
    row = dict(row)
    row['产品分类'] = str(rec.get('product_category') or '/')
    row['主场景标签'] = str(rec.get('primary_scene') or '/')
    # 2026-12-12：细粒度场景标签只用于新场景检索，不参与主场景/场景簇判定。
    row['新主场景标签'] = str(rec.get('fine_primary_scene') or '/')
    row['新场景标签'] = str(rec.get('fine_scene_tags') or '/')
    row['场景标签'] = str(rec.get('scene_tags') or '/')
    row['性质族'] = str(rec.get('nature') or '/')
    row['内含性质族'] = str(rec.get('inner_natures') or '/')
    row['分类置信度'] = str(rec.get('classification_confidence') or '/')
    row['复核状态'] = str(rec.get('review_status') or '/')
    row['_catalog_sku_key'] = str(rec.get('sku_key') or '')
    row['_catalog_pid'] = str(rec.get('pid') or '')
    row['_catalog_nature'] = nature_key(rec.get('nature'))
    row['_catalog_nature_label'] = str(rec.get('nature') or '/')
    row['_catalog_cluster'], row['_catalog_cluster_src'] = catalog_cluster(rec)
    row['_catalog_classification_version'] = str(rec.get('classification_version') or CATALOG_VERSION)
    return row


def inner_nature_set(rec):
    """内含性质族拆成集合，兼容顿号/逗号/斜杠分隔。"""
    text = str(rec.get('inner_natures') or '')
    parts = []
    for chunk in text.replace('、', ',').replace('，', ',').replace('/', ',').split(','):
        part = chunk.strip()
        if part:
            parts.append(part)
    return set(parts)


def validate_classification(rec):
    required = ('product_category', 'primary_scene', 'scene_tags', 'nature',
                'inner_natures', 'classification_basis', 'classification_confidence',
                'review_status', 'inner', 'original_class')
    missing = [key for key in required if rec.get(key) in (None, '')]
    if missing:
        raise ValueError('目录商品 %s 缺少重分类字段：%s' % (rec.get('pid'), '、'.join(missing)))
    # review_status 合法值：已判 / 已按内配复核 / 自动通过 / 需复核。
    # 2026-12-10：真正新增 SKU 走「自动轻量分类」写「自动通过」（分类值现算同源、进目录 records
    # 可被单品摘取；倍率/售罄/身份仍独立判定），不落入下面的「需复核」闸门。
    # 守门裁定：本判断逻辑保留不变，只靠新 SKU 的 review_status 值不触发，不删判断、不放宽 L0。
    if rec.get('review_status') == '需复核':
        raise ValueError('目录商品 %s 尚需人工复核，不能参与正式选品' % rec.get('pid'))
    # 内配主导族一致性（2026-12-07）：内配仅坚果炒货(±蜜饯果干)的礼盒若标成
    # 「综合食品礼盒」，会与同套坚果被当成异族放过同性质去重，QC 也按同一标签复算漏判。
    # 只拦这种「坚果主导却标综合」的明确误标；含肉/水产/烘焙等多族的真综合礼盒不受影响。
    inner = inner_nature_set(rec)
    if ('坚果炒货' in inner and inner <= {'坚果炒货', '蜜饯果干'}
            and str(rec.get('nature')) == '综合食品礼盒'):
        raise ValueError(
            '目录商品 %s（%s）内配仅坚果炒货±蜜饯果干，却标注「综合食品礼盒」：'
            '会导致同套两件坚果被当成异族。应改为「坚果炒货」并复核分类依据。'
            % (rec.get('pid'), rec.get('name')))
    # 2026-12-08 油系交叉校验闸门：original_class 含油系词，但 nature/product_category
    # 落入坚果/糕点/糖果/蜜饯等休闲族，说明油料作物词（花生/核桃/玉米等）抢先误归。
    # 与 reclassify_catalog.OVERRIDES 食用油词表形成生产端+校验端双向闭环。
    oil_words = ('植物油', '食用油', '油脂', '油')
    snack_like = {'坚果炒货', '烘焙面点', '糕点饼干', '糖果巧克力', '蜜饯果干'}
    if any(w in str(rec.get('original_class') or '') for w in oil_words):
        nature = str(rec.get('nature') or '')
        category = str(rec.get('product_category') or '')
        if nature in snack_like or category in snack_like:
            raise ValueError(
                '目录商品 %s（%s）原大类含油系词，却标注「%s / %s」休闲族：'
                '油料作物词抢先误归，应归「食用油」。'
                % (rec.get('pid'), rec.get('name'), nature, category))
