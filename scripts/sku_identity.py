# -*- coding: utf-8 -*-
"""商品稳定身份：不再用 P0000 这类序号当目录 join key。

背景：P#### 是 extract_pool 按扫描顺序分配的本地序号，在线金山价册插入/删除/
改名一行，序号就会整体漂移；内置选品目录若按旧序号 join，会把人工暂停、产品分类、
性质族错套到另一件商品上。本模块用「品牌 + 品名 + 规格 + 内配」的内容哈希做身份，
与扫描顺序、工作目录、来源行号都无关；价格/备注/图片变化不影响身份。

身份字段刻意不含「来源行号」：价册插行后行号必然变，含进去等于每次都判成新商品。
也不含价格：调价是同一件商品，应保留人工状态与分类。
"""
import hashlib
import re

IDENTITY_FIELDS = ('brand', 'name', 'spec', 'inner')
SEP = '\x1f'


def norm_text(value):
    """普通文本：全角空格转半角，折叠空白，忽略大小写。"""
    text = '' if value is None else str(value)
    text = text.replace('\u3000', ' ')
    text = re.sub(r'\s+', ' ', text).strip()
    return text.casefold()


def norm_brand(value):
    """品牌：连空白都不算差异（与价册 norm_brand / 目录 _norm_brand 同口径）。"""
    text = '' if value is None else str(value)
    text = text.replace('×', 'x').replace('\u3000', '')
    text = re.sub(r'\s+', '', text)
    return text.casefold()


def norm_spec(value):
    text = '' if value is None else str(value)
    text = text.replace('\u3000', ' ').replace('×', '*').replace('＊', '*')
    text = re.sub(r'\s+', '', text)
    return text.casefold()


def identity(row):
    """从产品池行或目录记录抽取身份四元组（同时兼容中英文字段名）。"""
    return {
        'brand': norm_brand(row.get('品牌') if row.get('品牌') is not None else row.get('brand')),
        'name': norm_text(row.get('品名') if row.get('品名') is not None else row.get('name')),
        'spec': norm_spec(row.get('规格') if row.get('规格') is not None else row.get('spec')),
        'inner': norm_text(row.get('内配') if row.get('内配') is not None else row.get('inner')),
    }


def sku_key(row):
    """稳定身份键：S + 16 位十六进制。相同商品在任何工作目录、任何快照都同键。"""
    ident = identity(row)
    raw = SEP.join(ident[f] for f in IDENTITY_FIELDS)
    return 'S' + hashlib.sha1(raw.encode('utf-8')).hexdigest()[:16]


def resolve_key(row):
    """取记录的稳定身份键；若 _sku_key 已过期（价册改了字段却没重提取），按原文重算。"""
    base = sku_key(row)
    given = str(row.get('_sku_key') or row.get('sku_key') or row.get('稳定身份') or '')
    if given == base or given.startswith(base + '-'):
        return given
    return base


def same_identity(left, right, strict=True):
    """两份记录是否同一商品。strict=False 仅用于旧版目录缺规格字段的迁移桥。"""
    left_key = resolve_key(left)
    right_key = resolve_key(right)
    if left_key and right_key and left_key != right_key:
        return False  # 价册里四字段相同但确为两行的商品，靠确定性后缀区分
    a, b = identity(left), identity(right)
    for field in IDENTITY_FIELDS:
        av, bv = a[field], b[field]
        if not strict and field == 'spec' and (not av or not bv):
            continue
        if av != bv:
            return False
    return True


def identity_label(row):
    ident = identity(row)
    return '%s / %s / %s / 内配:%s' % (
        ident['brand'] or '/', ident['name'] or '/',
        ident['spec'] or '/', ident['inner'] or '/')


def legacy_name_key(row):
    """旧目录没有规格字段时的兜底匹配键：品牌 + 品名（严格原文，不做标点剥离）。"""
    ident = identity(row)
    return (ident['brand'], ident['name'])
