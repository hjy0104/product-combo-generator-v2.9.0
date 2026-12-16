# -*- coding: utf-8 -*-
"""按约束规则在本地枚举产品组合，不向上下文输出全表。

用法：
    python gen_combo.py --pool build/products.jsonl --rules rules.json --out build/combos.json

实现要点：
  * 产品池用 pandas 装载并做数值规整（无 pandas 时自动退回 json 逐行读，结果一致）；
  * 组合枚举是纯 Python 的 DFS 剪枝，避免 pandas 逐行 apply 的性能陷阱；
  * 场景（scenario）：category.scenarios 每块一套槽位 + 自己的预算/配额，逐场景求解后
    跨场景统一挑选；不写 scenarios 时沿用 category.slots（单一结构，场景列标「综合」）；
  * 场景簇（scene.cluster，用户 2026-11-24 **最高优先级**）：一个方案只服务一个场景——
    米面粮油（staple）与坚果/糕点/肉休食/饮料（snack）绝不同套。按场景显式 clusters 或
    scene_map 关键词判定允许的簇，候选阶段就过滤、叶层再校验，跨簇整套作废；
    判定表 assets/scene.clusters.json，结论写进 meta.scene_cluster；
  * 热门搭配（pairing.hot_pairs）：a/b 两组各至少一款同现即命中，每条加分、单套封顶；
  * 套内品牌不重复、跨套品名不重复（同一档位内品名唯一），品牌/品名比对走归一化键；
  * 春节限定优先规则（seasonal）：活动窗口内按「品牌 + 独家定制/常温款」分层，
    **只有该品类真的出现在槽位里（占比 ≥ min_share）才强制首选款**，否则完全不干预；
    每组两层：指定款 → 其他品牌或标品。可用 --no-seasonal / --seasonal-mode 覆盖；
  * 春节固定套（seasonal.fixed_sets）：任务主题是春节/年货时，额外各出 1 套指定款方案
    （周黑鸭常温款 / 特诺娜 / 纽仕兰 3.6g 纯牛奶），锚点槽位是硬要求，不拿别的品牌顶替；
    锚点缺货只跳过并披露，锚点有货却凑不出组合则整单失败（由 QC 卡住）；
  * 全局选品口径（selection）：单件倍率必须落在 [1.2, 3.0]、只保留消费者能认出的品牌、
    选品三层优先（【定制】【入仓】→ 知名品牌 → 其他产品填充）、选品不看链接（礼品渠道，
    不核京东/淘宝有货）、可达倍率低于 2.0 时按知名品牌优先排序并尽量出 2 套
    （配置在 assets/selection.json，用户 2026-11-22 / 11-23 定）；
  * 常驻固定套（assets/fixed.sets.json）：不受春节主题闸门限制，每次生成方案都出 1 套
    （当前是「上海品牌套」，锚点=上海牌），锚点缺货跳过并披露；
  * 规则文件见 references/rules.md。

产物 combos.json：{"meta", "stats", "sets":[{no, items[], sum_k, sum_m, ratio, quote, margin}]}
"""
import argparse
import copy
import datetime
import itertools
import json
import math
import re
import sys
import unicodedata
from pathlib import Path

import os

sys.path.insert(0, str(Path(__file__).resolve().parent))
import nature_map          # 产品性质族（同一方案内不放同性质产品）
import scene_cluster       # 场景簇（一个方案只服务一个场景，用户 2026-11-24 最高优先级）
import catalog_runtime     # 主选品目录默认路径与分类注入
import slot_cond           # 品类槽位条件防呆（固定口径 39，2026-12-10）：归一化 + 死条件闸门
import fallback_relax      # 降级放宽阶梯（2026-12-11）：实出不足配额时逐级放宽、补齐即停

# COMBO_NO_PANDAS=1 可强制走标准库路径（用于两条路径结果一致性自测）
FORCE_STDLIB = os.environ.get('COMBO_NO_PANDAS') == '1'
try:
    import pandas as pd
    if FORCE_STDLIB:
        pd = None
except ImportError:  # 无 pandas 也能跑
    pd = None

TIER_PTS = {'S': 1.0, 'A': 0.8, 'B': 0.5}


def catalog_order_rank(row):
    """主选品目录行序（2026-12-08）：同品类内双标签→仅独家→其他，档内品牌知名度→性价比。
    方案生成默认第一时间应用目录，候选与跨方案挑选按目录行序优先；不改任何硬约束。
    """
    try:
        return int((row or {}).get('_catalog_sort_rank') or 10 ** 9)
    except (TypeError, ValueError):
        return 10 ** 9


def catalog_set_order(pids, by_pid):
    return sum(catalog_order_rank((by_pid or {}).get(p)) for p in (pids or []))
NUM_COLS = ('代发价', '集采价', '市场价', '京顺代发价', '税率')

# 热门搭配（pairing.hot_pairs）加分：每条 +0.10，单套最多 +0.20
HOT_PAIR_BONUS = 0.10
HOT_PAIR_CAP = 0.20

# 大类为空时的细分品类兜底
SUBCAT_RULES = [
    ('坚果', ['坚果', '果仁']),
    ('糖果', ['糖果', '奶糖', '软糖', '酥糖', '牛轧', '棒棒糖']),
    ('巧克力', ['巧克力']),
    ('蜜饯果干', ['蜜饯', '果脯', '山楂', '话梅', '陈皮', '葡萄干', '芒果干', '桂圆', '红枣']),
    ('牛肉', ['牛肉', '牛排', '牛腱']),
    ('卤味', ['鸭', '鸡爪', '卤', '酱']),
    ('大米', ['大米', '香米', '稻']),
    ('食用油', ['油']),
    ('调味品', ['酱油', '蚝油', '醋', '调味', '酱料']),
    ('乳品', ['奶', '酸奶', '乳']),
    ('糕点', ['糕', '饼', '酥', '曲奇']),
    ('果汁', ['汁']),
    ('茶', ['茶']),
]


def num(v):
    if v is None or v == '':
        return None
    if isinstance(v, (int, float)):
        return None if v != v else float(v)   # NaN 判定
    try:
        return float(str(v).replace(',', '').strip())
    except ValueError:
        return None


def subcat(r):
    cls = str(r.get('大类') or '').replace('\n', '').replace(' ', '').strip()
    if cls:
        return cls
    nm = str(r.get('品名') or '')
    for tag, kws in SUBCAT_RULES:
        if any(k in nm for k in kws):
            return tag
    return nm[:4] or '其他'


# ---------------- 归一化：品牌 / 品名去重口径 ----------------
BRAND_SPLIT = '/、，,|｜+＋'

def norm_key(v):
    """全角转半角 + 去所有空白 + 小写。只做等价化，不改语义（规格数字全部保留）。"""
    if v is None:
        return ''
    s = unicodedata.normalize('NFKC', str(v))
    return ''.join(s.split()).lower()


def name_key(v):
    """品名键：同一款产品在价册里常出现全角/半角括号、空格差异，必须归一化后才能判重。"""
    return norm_key(v)


def brand_parts(v):
    """品牌拆成集合：多品牌单元格（如「橙心有礼/佬滋味」）按分隔符拆开，任一重合即视为同品牌。"""
    s = unicodedata.normalize('NFKC', str(v or '')).replace('／', '/')
    out = set()
    for part in s.replace('\n', ',').replace('，', ',').split(','):
        cur = ''
        for ch in part:
            if ch in BRAND_SPLIT:
                if cur.strip():
                    out.add(norm_key(cur))
                cur = ''
            else:
                cur += ch
        if cur.strip():
            out.add(norm_key(cur))
    out.discard('')
    return out


# ---------------- 规格量纲 / 单位成本 / 粮油占比（2026-12-14，固定口径 66） ----------------
# 背景：技能此前只有「单件价格区间（min_price / max_price）」，没有「单位成本」维度。
# 后果实测：用户要「实惠粮油组合」，脚本会选进 72 元/500ml×2 的礼盒油（合 72 元/L），
# 而不是 73 元/5L 的桶装油（合 14.6 元/L）——同价钱差 5 倍油量，「实惠」在规则里无法表达。
# 同理「以粮油为主 / 少量搭配 / 不搭配」也只能靠件数猜，没有金额占比约束。
# 本段补两个维度（**默认不启用，不配参数逐字节零回归**）：
#   ① 槽位级 unit_price_max / unit_price_min：按元/L 或元/kg 卡单位成本；
#   ② 场景级 other.staple_share_min / staple_share_max：粮油金额占 Σ集采价的比例带。
# 两个都是硬约束（在候选筛 / 枚举阶段剪枝），不是软加分。
_SPEC_UNITS = (
    ('ml', 'vol', 0.001), ('毫升', 'vol', 0.001),
    ('l', 'vol', 1.0), ('升', 'vol', 1.0),
    ('kg', 'wt', 1.0), ('千克', 'wt', 1.0), ('公斤', 'wt', 1.0),
    ('g', 'wt', 0.001), ('克', 'wt', 0.001), ('斤', 'wt', 0.5),
)
_SPEC_UNIT_MAP = {u: (k, f) for u, k, f in _SPEC_UNITS}
_SPEC_RE = re.compile(r'(\d+(?:\.\d+)?)\s*(ml|毫升|l|升|kg|千克|公斤|g|克|斤)', re.I)
_SPEC_MUL_RE = re.compile(r'\s*[*x×X]\s*(\d+)')
_SPEC_CACHE = {}
_UNIT_LOG_DONE = set()

# 粮油判定（「粮油为主」的口径底座）：只算粮 + 油，不算调味品 / 豆制品 / 蔬菜酱菜——
# 否则「海天调味品礼盒 2300ml」会被当成粮油，粮油占比虚高，反而掩盖「零食堆件数」。
# 口径按【产品分类】精确到 6 个值（不用「大类 含 谷物」，否则冲调燕麦、方便食品会被算成粮食）：
DEFAULT_STAPLE_CLASS_WORDS = ('大米', '面粉挂面', '面粉/挂面', '杂粮谷物', '杂粮/玉米', '食用油')
DEFAULT_STAPLE_NATURES = ('大米', '面粉挂面', '杂粮玉米', '杂粮/玉米', '食用油', '粮油礼盒')


def spec_amount(spec):
    """把「规格」解析成 {'vol': 升, 'wt': 公斤}（解析不出的一侧为 None）。

    覆盖价册实际写法：5L / 500ml*2 / 330g*3 / 350g*5包/袋 / 1.25kg/袋 / 200ml*10。
    取第一个「数字+单位」，紧跟的 *N / ×N / xN 视为倍数（联包、箱装）。
    返回 None 表示整条解析不出 → 调用方按「单位成本无法核算」处理，不静默放行。
    """
    s = str(spec or '').strip()
    if not s:
        return None
    cached = _SPEC_CACHE.get(s)
    if cached is not None:
        return cached
    low = unicodedata.normalize('NFKC', s).replace(' ', '').lower()
    out = {'vol': None, 'wt': None}
    m = _SPEC_RE.search(low)
    if m:
        unit = m.group(2)
        try:
            base = float(m.group(1))
        except ValueError:
            base = None
        kind, factor = _SPEC_UNIT_MAP.get(unit, (None, 1.0))
        if base is not None and kind:
            mul = 1
            mm = _SPEC_MUL_RE.match(low, m.end())
            if mm:
                mul = int(mm.group(1)) or 1
            out[kind] = round(base * factor * mul, 4)
    _SPEC_CACHE[s] = out
    return out


def unit_price_of(row, field, unit='auto'):
    """单品单位成本 → (元/单位, 量纲 'L' 或 'kg')；核算不出返回 (None, None)。

    unit='auto'（默认）优先按净重（元/kg），无净重再按容量（元/L）。
    粮油槽实测都只有单一量纲，auto 足够；要强约束就写 unit_price_unit='L' / 'kg'。
    """
    amt = spec_amount(row.get('规格'))
    if not amt:
        return None, None
    price = num(row.get(field))
    if price is None:
        return None, None
    vol, wt = amt.get('vol'), amt.get('wt')
    if unit in ('L', 'l', '升', 'vol'):
        if vol and vol > 0:
            return price / vol, 'L'
        return None, None
    if unit in ('kg', 'KG', '公斤', 'wt'):
        if wt and wt > 0:
            return price / wt, 'kg'
        return None, None
    if wt and wt > 0:
        return price / wt, 'kg'
    if vol and vol > 0:
        return price / vol, 'L'
    return None, None


def apply_unit_price(rows, slot, field):
    """槽位级单位成本过滤（成对返回 通过行, 统计）。

    slot.unit_price_max / unit_price_min 单位是「元/L」或「元/kg」（按 unit_price_unit 定，
    缺省 auto）。解析不出规格的行按「无法核算」剔除并计数，不静默放行——
    「实惠」这个诉求下，无法核算单位成本的礼盒本身就是可疑款。
    """
    up_max = num(slot.get('unit_price_max'))
    up_min = num(slot.get('unit_price_min'))
    if up_max is None and up_min is None:
        return rows, None
    unit = str(slot.get('unit_price_unit') or 'auto')
    keep, no_spec, dims = [], 0, set()
    for r in rows:
        v, u = unit_price_of(r, field, unit)
        if v is None:
            no_spec += 1
            continue
        dims.add(u)
        if up_max is not None and v > float(up_max) + 1e-9:
            continue
        if up_min is not None and v < float(up_min) - 1e-9:
            continue
        keep.append(r)
    stat = {'kept': len(keep), 'dropped': len(rows) - len(keep), 'no_spec': no_spec,
            'unit': '/'.join(sorted(dims)) or unit, 'max': up_max, 'min': up_min}
    key = (slot.get('name'), up_min, up_max, unit)
    if key not in _UNIT_LOG_DONE:
        _UNIT_LOG_DONE.add(key)
        lim = []
        if up_max is not None:
            lim.append('≤%s 元/%s' % (up_max, stat['unit']))
        if up_min is not None:
            lim.append('≥%s 元/%s' % (up_min, stat['unit']))
        print('  槽位「%s」单位成本 %s：剔除 %d 件（规格无法核算 %d 件），留 %d 件'
              % (slot.get('name') or '', '、'.join(lim), stat['dropped'], no_spec, stat['kept']))
    return keep, stat


def staple_flag(row, class_words=None, natures=None):
    """是否算「粮油」（粮 + 油，不含调味品/豆制品/酱菜）。用于场景级粮油金额占比带。

    判定顺序：性质族命中 → 【产品分类】命中 6 个粮油值 → 产品分类为空时退回大类。
    不用「大类 含 谷物」：谷物加工制品里还混着冲调燕麦、速食粥，会把零食算成粮食。
    """
    nt_raw = natures if natures is not None else DEFAULT_STAPLE_NATURES
    nat = str(row.get('_nature') or row.get('性质族') or '').strip()
    if nat:
        nt = {norm_key(x) for x in nt_raw}
        if norm_key(nat) in nt:
            return True
    cw = class_words if class_words is not None else DEFAULT_STAPLE_CLASS_WORDS
    cls = str(row.get('产品分类') or '').strip()
    if cls:
        return any(w in cls for w in cw)
    big = str(row.get('大类') or '')
    return any(w in big for w in ('植物油', '大米', '谷物加工'))


def staple_share_of(items, by_pid, key='k'):
    """一套方案的粮油金额占比（Σ粮油集采价 ÷ Σ集采价），供披露与 QC 复算。"""
    tot = sum((it.get(key) or 0) for it in items)
    if not tot:
        return 0.0
    st = 0.0
    for it in items:
        rec = by_pid.get(it.get('pid')) or {}
        flag = rec.get('_staple')
        if flag is None:
            flag = staple_flag(rec)
        if flag:
            st += it.get(key) or 0
    return round(st / tot, 4)


# ---------------- 春节限定优先规则（seasonal） ----------------
SEASONAL_FILE = Path(__file__).resolve().parent.parent / 'assets' / 'seasonal.chunjie.json'
# 全局选品口径与常驻固定套（用户 2026-11-22 / 11-23 定的固定规则）
SELECTION_FILE = Path(__file__).resolve().parent.parent / 'assets' / 'selection.json'
_SEL_CFG_CACHE = {}


def selection_cfg():
    """读 assets/selection.json 原始配置（带缓存）；缺失/损坏返回 {}。"""
    if 'cfg' not in _SEL_CFG_CACHE:
        try:
            _SEL_CFG_CACHE['cfg'] = json.loads(SELECTION_FILE.read_text(encoding='utf-8'))
        except (OSError, ValueError):
            _SEL_CFG_CACHE['cfg'] = {}
    return _SEL_CFG_CACHE['cfg']


def sellout_exclude():
    """2026-12-16 用户点名禁售的全局硬排除词（代码层默认常量，rules 覆盖不了）。

    selection.json 的 blacklist.extra_exclude 只增不减（默认常量兜底 + 配置补充），
    不读 rules.json。与口径14「库存售罄后下架」是两套独立排除：口径14用完整短语，
    这里是用户新点名的「售完即止」备注 /「每日缤纷枣795g」品名。
    """
    cfg = selection_cfg()
    return ((cfg.get('blacklist') or {}).get('extra_exclude') or {})


SELLOUT_EXCLUDE = sellout_exclude()


def item_ratio_enabled(price=None):
    """单件倍率硬门槛是否生效（2026-12-11 用户拍板可停用）。

    rules.price 显式写了 item_ratio_min/max 就按 rules 生效（单任务可临时恢复）；
    否则看 selection.json item_ratio.enabled（缺省 true）。
    """
    if price and (price.get('item_ratio_min') is not None or
                  price.get('item_ratio_max') is not None):
        return True
    return (selection_cfg().get('item_ratio') or {}).get('enabled', True) is not False


def brands_open_all():
    """品牌白名单是否全量开放（selection.json brands.open_all=true，2026-12-11 用户拍板）。"""
    return bool((selection_cfg().get('brands') or {}).get('open_all'))
GIFT_WORDS = ('礼盒', '礼袋', '提篮', '礼包', '福袋', '礼')
# 2026-12-09 视觉补充试点：文字一票否决词（品名命中时视觉不得推翻）
GIFT_NEGATIVE_WORDS = ('散装', '袋装', '罐装', '瓶装', '单品', '散称', '裸装', '称重')
# 2026-12-11 装型 pack_type（固定口径 47）：实用装判定词表——按品名规格/刚需词命中。
# 米面粮油这类刚需品，品名多是「5kg/5L/量贩/桶/袋/大米/花生油」，不含礼盒词，
# 在 gift_only=true 下会被一刀切剔掉。装型模式下用本词表把它们识别为 practical。
PRACTICAL_WORDS = ('kg', 'KG', '5L', '2.5L', '1.8L', '1L', 'L/桶', 'L/瓶', '升', '毫升',
                   'ml', 'ML', '量贩', '家庭装', '桶', '袋', '瓶', '大米', '稻花香', '长粒香',
                   '五常', '小米', '杂粮', '面粉', '挂面', '食用油', '花生油', '菜籽油',
                   '调和油', '大豆油', '玉米油', '稻米', '香米')
# 三种装型值：gift 礼盒装 / practical 实用装 / any 不限（默认槽位未声明时按全局 gift_only）
PACK_TYPES = ('gift', 'practical', 'any')
ALWAYS_SETS_FILE = Path(__file__).resolve().parent.parent / 'assets' / 'fixed.sets.json'
BRAND_SETS_FILE = Path(__file__).resolve().parent.parent / 'assets' / 'fixed.sets.brand.json'
# 场景化锚点套（用户 2026-12-11）：主品=周黑鸭/袋鼠先生/特诺娜，配品随场景槽位，
# 只在亲和场景簇匹配时出1套。默认关，rules.other.anchor_scene_sets=true 才启用。
ANCHOR_SCENE_FILE = Path(__file__).resolve().parent.parent / 'assets' / 'anchor.scene.sets.json'
# 场景簇（用户 2026-11-24，优先级最高）：一个方案只服务一个场景
SCENE_CLUSTER_FILE = Path(__file__).resolve().parent.parent / 'assets' / 'scene.clusters.json'
# 档期品牌优先（用户 2026-12-08，默认已开）：每年 12-01~02-28 组合/单品方案
# 在符合需求前提下优先出包含 周黑鸭/特诺娜/袋鼠先生/指定纽仕兰 3.6g 牛奶 的方案
DATE_PREFER_FILE = Path(__file__).resolve().parent.parent / 'assets' / 'date.brand.prefer.json'
# 2026-12-12 多节日特化：档位候选索引 + 品类代表品牌映射（均为软加分，缺省关闭、历史零回归）
TIER_INDEX_FILE = Path(__file__).resolve().parent.parent / 'assets' / 'tier.candidate.index.json'
CATEGORY_BRAND_MAP_FILE = Path(__file__).resolve().parent.parent / 'assets' / 'category.brand.map.json'
# 2026-12-12 品类品牌索引（默认打开）：场景→品类→品牌→产品检索加速，品牌按
# 独家/入仓/知名/其他四档在同档内软排序。与静态头部品牌表 category_brand_map 无关。
BRAND_INDEX_FILE = Path(__file__).resolve().parent.parent / 'assets' / 'brand.index.json'
# 2026-12-15 固定口径 67：结构配比模板（2~8 件：并重 / 主次 / 一主多配），
# 按【代发价】占比软参考，只进 score_set 排序加分，不剪枝、不卡硬约束。
PROPORTION_FILE = Path(__file__).resolve().parent.parent / 'assets' / 'proportion.templates.json'


def _parse_md(s):
    parts = [x for x in str(s).strip().replace('/', '-').replace('.', '-').split('-') if x]
    if len(parts) != 2:
        raise ValueError(f'日期应为 MM-DD：{s!r}')
    return int(parts[0]), int(parts[1])


def window_active(today, win):
    """支持跨年窗口（如 11-15 ~ 02-28）"""
    a = _parse_md((win or {}).get('start') or '01-01')
    b = _parse_md((win or {}).get('end') or '12-31')
    md = (today.month, today.day)
    return a <= md <= b if a <= b else (md >= a or md <= b)


def _active_window(today, s):
    """多节日窗口互斥命中（2026-12-12，入口留口子，换节只改配置一处）。

    用法（在 seasonal.chunjie.json / date.brand.prefer.json 或 rules 同名键下写 windows 数组，
    每个元素是"窗口条目自带覆盖"的自包含配置）：
      "windows": [
        {"window": {"start": "11-15", "end": "02-28"}, "groups": [...]},          # seasonal 侧
        {"window": {"start": "05-20", "end": "06-20"}, "groups": [...]}           # 端午窗口（换册时再补）
      ]
      date_prefer 侧同理，把 groups 换成 brands / prefer_products / weight 等覆盖字段。

    行为：
      * 没有 windows（或为空）：完全沿用 s['window'] 单窗口分支——历史任务逐字节零回归；
      * 有 windows：按 today 逐窗口用 window_active 判定，只取【唯一】命中的那条；
        命中后把该元素的覆盖字段（除 window、下划线说明键外）合并进 s，并把 s['window']
        指向命中窗口，供 reason / 下游 groups 使用。多条同时命中属配置错误，按"节日切换
        非叠加"只取第一条并留 _windows_overlap 痕迹；一条都不命中则 active=False。
    同一 run 只有一个节日 active，绝不叠加多个节日的 groups/brands。
    """
    windows = s.get('windows')
    if not isinstance(windows, list) or not windows:
        return window_active(today, s.get('window'))
    hit = None
    overlap = []
    for w in windows:
        if isinstance(w, dict) and window_active(today, w.get('window')):
            if hit is None:
                hit = w
            else:
                overlap.append(str((w.get('window') or {}).get('start') or '?'))
    if hit is None:
        s['_windows_hit'] = None
        return False
    s['_windows_hit'] = hit.get('window') or {}
    if overlap:
        s['_windows_overlap'] = overlap   # 留痕；仍只取第一条，不叠加
    for k, v in hit.items():
        if k == 'window' or str(k).startswith('_'):
            continue
        s[k] = v
    s['window'] = hit.get('window') or {}
    return True


def resolve_today(today=None):
    raw = today or os.environ.get('COMBO_TODAY')
    if raw:
        return datetime.date.fromisoformat(str(raw).strip())
    return datetime.date.today()


def load_seasonal(rules, today=None, mode=None):
    """把春节限定规则装进 rules['seasonal']。

    rules.json 里只写局部覆盖（如 {"mode": "score"}）时与默认档案合并，
    不要把整份默认配置顶掉——否则「只想换个模式」会变成「一条规则都没有」。
    """
    default = None
    try:
        default = json.loads(SEASONAL_FILE.read_text(encoding='utf-8'))
    except FileNotFoundError:
        pass
    own = rules.get('seasonal')
    if isinstance(own, dict) and default:
        s = {k: v for k, v in default.items() if not str(k).startswith('_')}
        s.update({k: v for k, v in own.items() if not str(k).startswith('_')})
        if isinstance(own.get('window'), dict):
            win = dict(default.get('window') or {})
            win.update(own['window'])
            s['window'] = win
    else:
        s = own if isinstance(own, dict) else default
    if not s or s.get('enabled') is False:
        rules['seasonal'] = {'active': False, 'reason': '未配置文件或被关闭'}
        return rules['seasonal']
    s = dict(s)
    if mode:
        s['mode'] = mode
    s.setdefault('mode', 'score')
    if s.get('mode') == 'off':
        s['active'] = False
        s['reason'] = '按参数关闭'
        rules['seasonal'] = s
        return s
    day = resolve_today(today)
    s['today'] = day.isoformat()
    # 2026-12-12 多节日互斥：无 windows 时 _active_window 完全等价于原 window_active
    s['active'] = _active_window(day, s)
    s['reason'] = (f"活动期 {s.get('window', {}).get('start')} ~ {s.get('window', {}).get('end')}"
                   if s['active'] else
                   f"不在活动期（{s.get('window', {}).get('start')} ~ {s.get('window', {}).get('end')}）")
    rules['seasonal'] = s
    return s


def load_date_prefer(rules, today=None):
    """档期品牌优先（用户 2026-12-08 要求，默认已开）。

    每年 12-01 ~ 次年 02-28：组合方案与单品方案在**符合需求**（硬约束、用户点名
    规则、预算、场景全部满足）的前提下，优先出包含指定品牌/指定产品的方案。
    性质是软优先（bonus）：只给打分加分，不锁死、不顶替用户点名的品牌，也不突破
    任何硬约束。配置在 assets/date.brand.prefer.json；rules.date_prefer 可局部
    覆盖（enabled / window / brands / prefer_products / weight），--no-date-prefer
    本次关闭。
    """
    conf = rules.get('date_prefer')
    if not isinstance(conf, dict):
        conf = {}
    try:
        cfg = json.loads(DATE_PREFER_FILE.read_text(encoding='utf-8'))
    except FileNotFoundError:
        cfg = {}
    if not isinstance(cfg, dict):
        cfg = {}
    s = {k: v for k, v in cfg.items() if not str(k).startswith('_')}
    own = {k: v for k, v in conf.items() if not str(k).startswith('_')}
    # 局部覆盖合并（窗口单独深合并，别让 rules 只想改 end 却把 start 顶掉）
    if isinstance(own.get('window'), dict) and isinstance(s.get('window'), dict):
        win = dict(s['window'])
        win.update(own.pop('window'))
        own['window'] = win
    s.update(own)
    s.setdefault('brands', [])
    s.setdefault('prefer_products', [])
    s.setdefault('weight', 0.12)
    s.setdefault('mode', 'bonus')
    if s.get('enabled') is False:
        s['active'] = False
        s['reason'] = '配置或参数关闭'
        rules['date_prefer'] = s
        return s
    day = resolve_today(today)
    s['today'] = day.isoformat()
    # 2026-12-12 多节日互斥：无 windows 时 _active_window 完全等价于原 window_active
    s['active'] = _active_window(day, s)
    s['reason'] = (f"档期 {s['window'].get('start')} ~ {s['window'].get('end')}"
                   if s['active'] else
                   f"不在档期（{s['window'].get('start')} ~ {s['window'].get('end')}）")
    rules['date_prefer'] = s
    return s


def date_pref_hit(r, dp):
    """单行是否命中档期品牌优先：品牌清单命中，或指定单品全部词命中。"""
    brands = {norm_key(b) for b in (dp.get('brands') or []) if str(b).strip()}
    if brands and (brand_parts(r.get('品牌')) & brands):
        return True
    for pr in (dp.get('prefer_products') or []):
        pb = str(pr.get('brand') or '').strip()
        terms = [str(t) for t in (pr.get('name_all') or []) if str(t).strip()]
        if pb and terms and norm_key(r.get('品牌')) == norm_key(pb) \
                and all(t in str(r.get('品名') or '') for t in terms):
            return True
    return False


def tag_date_prefer(rows, rules):
    """给池内命中行打 _date_pref=1（score_set 打分与逐件输出用）。返回命中件数。"""
    dp = rules.get('date_prefer') or {}
    if not dp.get('active'):
        return 0
    n = 0
    for r in rows:
        if date_pref_hit(r, dp):
            r['_date_pref'] = 1
            n += 1
    return n


# ---------------- 2026-12-12 多节日特化：档位候选索引 + 品类代表品牌映射（均软加分、缺省关闭） ----------------
# 红线：这两项只在 score_set 末尾做软加分，只影响「同样合规的套」之间的排序；
#       绝不进入 build_candidates / slot_rows / slot_candidates.take 的 top-N 截断，
#       不做任何硬过滤，不碰 match / brand_allow / 倍率 / 白名单 / 售罄 / 场景簇 / 性质族。
#       缺省 tier.weight=0、category_brand_map.enabled=false → active=False 完全跳过，
#       历史任务输出逐字节零回归。

def load_tier_index(rules):
    """装载档位候选索引（assets/tier.candidate.index.json）。weight 缺省 0 → active=False。

    bands 沿用 tier.strategy.json piece_curve 的 tier_max 断点（150/200/300/400/500/800/∞）
    作为【单品代发价】价位带；每档定义 anchor/main/support 各偏好哪些价位带。
    注意：单品价≠档位预算（口径32），这里只做「该价位单品适合在某档当什么角色」的软提示，
    不重定义 sum_max，不挑候选、不截断。rules.tier_index 可本次局部覆盖（含 weight）。
    """
    try:
        cfg = json.loads(TIER_INDEX_FILE.read_text(encoding='utf-8'))
    except (OSError, ValueError):
        cfg = {}
    if not isinstance(cfg, dict):
        cfg = {}
    s = {k: v for k, v in cfg.items() if not str(k).startswith('_')}
    own = rules.get('tier_index')
    if isinstance(own, dict):
        s.update({k: v for k, v in own.items() if not str(k).startswith('_')})
    w = num(s.get('weight'))
    w = 0.0 if w is None else max(0.0, float(w))
    s['weight'] = w
    s['active'] = w > 0            # weight=0 → 完全跳过，零回归
    rules['tier_index'] = s
    return s


def load_category_brand_map(rules):
    """装载品类代表品牌映射（assets/category.brand.map.json）。enabled 缺省 false → 关闭。

    结构 {品类: {brands:[...], basis:"..."}}；按 产品分类 命中品类且 品牌 命中代表列表，
    以件占比 × weight 软加分，与 hot_pairs/date_prefer 同构。只影响排序，不硬锁品牌。
    rules.category_brand_map 可本次局部覆盖（enabled / weight / map）。
    """
    try:
        cfg = json.loads(CATEGORY_BRAND_MAP_FILE.read_text(encoding='utf-8'))
    except (OSError, ValueError):
        cfg = {}
    if not isinstance(cfg, dict):
        cfg = {}
    s = {k: v for k, v in cfg.items() if not str(k).startswith('_')}
    own = rules.get('category_brand_map')
    if isinstance(own, dict):
        s.update({k: v for k, v in own.items() if not str(k).startswith('_')})
    w = num(s.get('weight'))
    w = 0.10 if w is None else max(0.0, float(w))
    s['weight'] = w
    s['enabled'] = bool(s.get('enabled', False))
    s['active'] = s['enabled'] and w > 0
    rules['category_brand_map'] = s
    return s


def load_brand_index(rules):
    """装载品类品牌索引（assets/brand.index.json）。默认 enabled=true（打开）。

    与 category_brand_map（静态头部品牌表，用户已否定）完全独立：本配置按产品分类
    品类内聚合，把品牌定级为 独家→入仓→知名→其他 四档，作为候选 take() 排序键。
    rules.brand_index 可本次局部覆盖（enabled / exclusive_min_count / warehouse_min_count）。
    配置不可读时整层跳过（active=False）、零回归，绝不 abort。
    """
    try:
        cfg = json.loads(BRAND_INDEX_FILE.read_text(encoding='utf-8'))
    except (OSError, ValueError):
        cfg = {}
    if not isinstance(cfg, dict):
        cfg = {}
    s = {k: v for k, v in cfg.items() if not str(k).startswith('_')}
    own = rules.get('brand_index')
    if isinstance(own, dict):
        s.update({k: v for k, v in own.items() if not str(k).startswith('_')})
    s['enabled'] = bool(s.get('enabled', True))          # 默认打开
    s['exclusive_min_count'] = max(1, int(num(s.get('exclusive_min_count')) or 1))
    s['warehouse_min_count'] = max(1, int(num(s.get('warehouse_min_count')) or 1))
    s['active'] = s['enabled']
    rules['brand_index'] = s
    return s


def annotate_brand_index(rows, rules):
    """基于目录全局池，给每行写 _brand_index_tier 与 _brand_index_hits（软排序字段）。

    分层口径（按『产品分类』品类内聚合，品牌键 brand_parts 归一）：
      T0 独家品牌：该(品类,品牌)下 exclusive_tag=是 的产品数 >= exclusive_min_count
      T1 入仓品牌：否则 warehouse_tag=是 的件数 >= warehouse_min_count
      T2 知名品牌：否则 brand_tier∈{S,A} 或 优先标记含『知名』
      T3 其他
    绝不改 _mark_level / 售罄 / 白名单 / 倍率等任何硬约束字段。
    数据缺失静默降级（该行中性档 T3），不 abort、不伪造。
    """
    out = {'enabled': False, 'annotated': 0, 'missing': 0, 'by_cat': {}}
    s = rules.get('brand_index') or {}
    if not s.get('active'):
        return out
    out['enabled'] = True
    ex_raw, wh_raw = num(s.get('exclusive_min_count')), num(s.get('warehouse_min_count'))
    ex_min = max(1, int(ex_raw)) if ex_raw is not None else 1
    wh_min = max(1, int(wh_raw)) if wh_raw is not None else 1

    # 1) 按 (品类, 品牌键) 聚合独家/入仓件数与知名标记
    agg = {}
    for r in rows:
        cat = str(r.get('产品分类') or '').strip()
        if not cat or cat == '/':
            continue
        parts = brand_parts(r.get('品牌'))
        if not parts:
            continue
        ex = 1 if str(r.get('_catalog_exclusive_tag') or r.get('exclusive_tag') or '').strip() == '是' else 0
        wh = 1 if str(r.get('_catalog_warehouse_tag') or r.get('warehouse_tag') or '').strip() == '是' else 0
        btier = str(r.get('_brand_tier') or r.get('brand_tier') or '').upper()
        tags = str(r.get('_catalog_brand_tags') or r.get('priority_tags') or '')
        known = 1 if (btier in ('S', 'A') or '知名' in tags) else 0
        for bk in parts:
            a = agg.setdefault((cat, bk), [0, 0, 0])
            a[0] += ex
            a[1] += wh
            a[2] = a[2] or known

    # 2) 定档：0=独家品牌 1=入仓品牌 2=知名 3=其他；hits=该档命中件数（同档内次级键，多者优先）
    level = {}
    for (cat, bk), (ex, wh, known) in agg.items():
        if ex >= ex_min:
            lv, hits = 0, ex
        elif wh >= wh_min:
            lv, hits = 1, wh
        elif known:
            lv, hits = 2, 1
        else:
            lv, hits = 3, 0
        prev = level.get((cat, bk))
        if prev is None or (lv, -hits) < (prev[0], -prev[1]):
            level[(cat, bk)] = (lv, hits)

    # 3) 写回每行（软排序字段）。多品牌取最佳档；缺品类/品牌→中性档 T3 + missing 计数
    for r in rows:
        cat = str(r.get('产品分类') or '').strip()
        best = None
        for bk in brand_parts(r.get('品牌')):
            v = level.get((cat, bk))
            if v is not None and (best is None or (v[0], -v[1]) < (best[0], -best[1])):
                best = v
        if best is None:
            r['_brand_index_tier'] = 3
            r['_brand_index_hits'] = 0
            out['missing'] += 1
        else:
            r['_brand_index_tier'] = best[0]
            r['_brand_index_hits'] = best[1]
            out['annotated'] += 1
        d = out['by_cat'].setdefault(cat or '(缺品类)', {'T0': 0, 'T1': 0, 'T2': 0, 'T3': 0})
        d['T%d' % r['_brand_index_tier']] += 1
    if out['missing']:
        print('  [warn] 品类品牌索引：%d 款缺产品分类/品牌，已按中性档(T3)处理（不中止、不伪造）'
              % out['missing'])
    return out


# ---------------- 固定口径 67：结构配比模板（2026-12-15 用户拍板） ----------------
# 用户口径：两件并重可从 50/50、主次明确可从 65/35、一主两配可从 50/30/20，比例仅供构思。
# 2~8 件的模板库在 assets/proportion.templates.json，口径表 references/proportions.md。
# 规则：按每件【代发价】÷ 本套 Σ代发价 的份额比对；软参考（只进 score_set 加分，不剪枝、
# 不卡硬约束）；并重型各件平权、不指定主品；件数不符的套不参与（不加不减）。默认关闭，零回归。
_CN_NUM = {'两': 2, '二': 2, '三': 3, '四': 4, '五': 5, '六': 6, '七': 7, '八': 8}


def proportion_fit(vals, shares):
    """配比贴合度 = 1 - 0.5×Σ|实际份额(降序) - 目标份额(降序)|，取值 0~1。

    1=完全贴合目标向量；0=完全偏离。vals 为各件【代发价】（由调用方按同一口径传入）。
    件数与目标向量长度不符 / 有非数值 / 合计≤0 → 返回 None（不参与打分，不加不减）。
    """
    try:
        nums = [float(v) for v in vals]
    except (TypeError, ValueError):
        return None
    tgt = []
    for s in (shares or []):
        try:
            tgt.append(float(s))
        except (TypeError, ValueError):
            return None
    if not nums or len(nums) != len(tgt):
        return None
    tot, t_tot = sum(nums), sum(tgt)
    if tot <= 0 or t_tot <= 0 or any(x < 0 for x in nums):
        return None
    act = sorted((v / tot for v in nums), reverse=True)
    tgt = sorted((t / t_tot for t in tgt), reverse=True)
    dev = sum(abs(a - b) for a, b in zip(act, tgt))
    return max(0.0, min(1.0, 1.0 - 0.5 * dev))


def _proportion_index(cfg):
    """模板索引：id / 中文标签 / 别名（全小写去空格）→ 模板 dict。"""
    idx = {}
    for t in (cfg.get('templates') or []):
        if not isinstance(t, dict):
            continue
        for key in [t.get('id'), t.get('label')] + list(t.get('aliases') or []):
            k = str(key or '').strip().lower().replace(' ', '').replace('\u3000', '')
            if k:
                idx[k] = t
    return idx


def resolve_proportion_template(raw, cfg):
    """把 rules.proportion_template 解析成模板 dict。

    支持写法：模板 id（N4_equal）/ 中文标签或别名（四件并重、两件主次、一主两配）/
    数字比例（65/35、50/30/20）/ dict（{"template": "...", "weight": 0.1} 或
    {"shares": [40, 25, 20, 15]}）。解析不了返回 None（调用方 warn 并忽略）。
    """
    templates = [t for t in (cfg.get('templates') or []) if isinstance(t, dict)]
    if isinstance(raw, dict):
        tid = raw.get('template') or raw.get('id') or raw.get('label')
        if tid is not None and str(tid).strip():
            t = resolve_proportion_template(str(tid), cfg)
            if t:
                return dict(t)
        shares = raw.get('shares')
        if isinstance(shares, (list, tuple)) and shares:
            try:
                sh = [float(x) for x in shares]
            except (TypeError, ValueError):
                sh = []
            tot = sum(sh)
            if len(sh) >= 2 and tot > 0 and all(x > 0 for x in sh):
                return {'id': 'custom', 'n': len(sh), 'kind': 'custom',
                        'label': '自定义配比 %d 件' % len(sh),
                        'shares': [x * 100.0 / tot for x in sh], 'aliases': []}
        return None
    if raw is None:
        return None
    norm = str(raw).strip().lower().replace(' ', '').replace('\u3000', '')
    if not norm:
        return None
    for suf in ('组合', '方案'):
        if norm.endswith(suf):
            norm = norm[:-len(suf)]
    idx = _proportion_index(cfg)
    if norm in idx:
        return dict(idx[norm])
    # 「N 件 + 型」写法：四件并重 / 3件主次 / 五件一主多配 ...
    n, rest = None, norm
    m = re.match(r'^([2-8])', norm)
    if m:
        n, rest = int(m.group(1)), norm[1:]
    elif norm[0] in _CN_NUM:
        n, rest = _CN_NUM[norm[0]], norm[1:]
    rest = rest[1:] if rest[:1] == '件' else rest
    if n:
        tid = None
        if any(w in rest for w in ('并重', '平权', '等权', '均衡', '平分')):
            tid = 'N%d_equal' % n
        elif any(w in rest for w in ('主次', '主副', '两级')):
            tid = 'N%d_main_sub' % n
        elif any(w in rest for w in ('一主', '金字塔', '递减', '多配', '主配')):
            tid = 'N2_main_sub' if n == 2 else 'N%d_pyramid' % n
        if tid and tid in idx:
            return dict(idx[tid])
    # 纯数字比例：65/35、50/30/20、60-25-15
    if re.match(r'^[\d./:：\-]+$', norm):
        parts = [x for x in re.split(r'[/:：\-]+', norm) if x]
        try:
            vals = [float(x) for x in parts]
        except ValueError:
            vals = []
        tot = sum(vals)
        if len(vals) >= 2 and tot > 0 and all(v > 0 for v in vals):
            pct = sorted((v * 100.0 / tot for v in vals), reverse=True)
            for t in templates:
                try:
                    ts = [float(x) for x in (t.get('shares') or [])]
                except (TypeError, ValueError):
                    continue
                t_tot = sum(ts)
                if not ts or t_tot <= 0 or len(ts) != len(pct):
                    continue
                ts = sorted((x * 100.0 / t_tot for x in ts), reverse=True)
                if all(abs(a - b) <= 0.6 for a, b in zip(ts, pct)):
                    return dict(t)
            return {'id': 'custom', 'n': len(vals), 'kind': 'custom',
                    'label': '自定义配比 %s' % '/'.join('%g' % v for v in vals),
                    'shares': [v * 100.0 / tot for v in vals], 'aliases': []}
    return None


def load_proportion_template(rules):
    """装载结构配比模板（固定口径 67，2026-12-15 用户拍板）。

    rules.proportion_template 未写/空 → active=False（默认关闭，历史任务逐字节零回归）。
    可写："N4_equal" / "四件并重" / "两件主次" / "一主两配" / "50/30/20"，
    或 dict {"template": "四件并重", "weight": 0.10} / {"shares": [40,25,20,15]}。
    软参考：只进 score_set 加分（贴合度 × weight，默认 0.10、上限 0.50），不剪枝、
    不卡硬约束、不动 is_main；并重型各件平权（不指定主品）。
    """
    try:
        cfg = json.loads(PROPORTION_FILE.read_text(encoding='utf-8'))
    except (OSError, ValueError):
        cfg = {}
    if not isinstance(cfg, dict):
        cfg = {}
    own = rules.get('proportion_template')
    if own in (None, '', False) or (isinstance(own, dict) and not own):
        s = {'active': False, 'reason': '未配置 proportion_template'}
        rules['proportion_template'] = s
        return s
    t = resolve_proportion_template(own, cfg)
    if not t:
        print('  [warn] proportion_template=%r 无法解析（可选：四件并重/两件主次/'
              '一主两配/50-30-20 等，模板见 assets/proportion.templates.json），本次忽略'
              % (own,))
        s = {'active': False, 'reason': '无法解析: %r' % (own,)}
        rules['proportion_template'] = s
        return s
    raw_shares = [float(x) for x in (t.get('shares') or [])]
    tot = sum(raw_shares) or 1.0
    shares = [round(x / tot, 4) for x in raw_shares]
    w = num(own.get('weight')) if isinstance(own, dict) else None
    if w is None:
        w = num(cfg.get('default_weight'))
    w = 0.10 if w is None else max(0.0, min(0.50, float(w)))
    kind = str(t.get('kind') or '')
    s = {'active': True, 'id': t.get('id'), 'label': t.get('label') or t.get('id'),
         'n': len(shares), 'kind': kind, 'equal': kind == 'equal',
         'shares': shares, 'basis': str(cfg.get('basis') or '代发价'),
         'weight': w, 'source': str(own)[:80]}
    rules['proportion_template'] = s
    print('  结构配比模板（固定口径67）：%s（目标占比 %s；口径=每件%s ÷ 本套Σ%s；'
          '软参考权重 %.2f；%s）'
          % (s['label'], '/'.join('%.0f%%' % (x * 100) for x in s['shares']),
             s['basis'], s['basis'], s['weight'],
             '并重=各件平权、不指定主品' if s['equal'] else '仅排序参考、不指定主品'))
    return s


def _price_band(v, edges):
    """单品代发价落在第几带：(,e0](e0,e1]...(e_last,∞) → 0..len(edges)。"""
    try:
        x = float(v)
    except (TypeError, ValueError):
        return None
    for i, e in enumerate(edges):
        try:
            if x <= float(e):
                return i
        except (TypeError, ValueError):
            continue
    return len(edges)


def _tier_key(sum_max, tier_edges):
    """档位预算 sum_max 落在哪个 tier_max 断点档（键与配置 tiers 一致；末档返回 'inf'）。"""
    try:
        x = float(sum_max)
    except (TypeError, ValueError):
        return None
    for e in tier_edges:
        try:
            if x <= float(e):
                return str(int(float(e))) if float(e) < 1e8 else 'inf'
        except (TypeError, ValueError):
            continue
    return 'inf'


def active_groups(rules):
    s = rules.get('seasonal') or {}
    return (s.get('groups') or []) if s.get('active') else []


# ---------------- 全局选品口径（selection，用户 2026-11-22） ----------------
def brands_in_clauses(clauses):
    """从条件串里抽出被点名的品牌（`品牌 = X` / `品牌 在 A,B`）。

    固定套锚点用这些条件锁定指定款，这些品牌是用户直接点名的，
    必须放行，不能被「只保留消费者能认出的品牌」白名单误杀。
    """
    out = set()
    for c in clauses or []:
        parts = str(c or '').strip().split(None, 2)
        if len(parts) < 3 or parts[0] != '品牌':
            continue
        op, val = parts[1], parts[2]
        if op == '=':
            out.add(val.strip())
        elif op == '在':
            out.update(x.strip() for x in val.replace('，', ',').split(',') if x.strip())
    return out


def load_always_sets(rules):
    """常驻固定套（assets/fixed.sets.json）：不受春节主题闸门限制，默认每次生成方案都出。

    与春节固定套的区别只有一道闸门：这批不看任务主题（用户 2026-11-22 明确要求
    「使用上海品牌的产品出一套」，且每次都要有）。锚点缺货同样跳过并披露，不换品牌顶替。
    """
    cfg = {}
    try:
        cfg = json.loads(ALWAYS_SETS_FILE.read_text(encoding='utf-8'))
    except FileNotFoundError:
        cfg = {}
    own = rules.get('fixed_always') if isinstance(rules.get('fixed_always'), dict) else {}
    merged = {k: v for k, v in cfg.items() if not str(k).startswith('_')}
    merged.update({k: v for k, v in own.items() if not str(k).startswith('_')})
    merged.setdefault('enabled', True)
    rules['fixed_always'] = merged
    return merged


def load_brand_sets(rules):
    """品牌锚点固定套（用户 2026-12-01 要求）：按任务主题二选一。

    - 上海品牌专题（rules 主题文字含 上海/海派/沪上）→ 只出 B01 紫燕套；
    - 其余任务（含非春节任务）→ 出 B02 科尔沁 + B03 袋鼠先生两套。
    与春节三条固定套、常驻上海套完全独立：本文件不顶替周黑鸭 F01，也不每次全出。
    """
    cfg = {}
    try:
        cfg = json.loads(BRAND_SETS_FILE.read_text(encoding='utf-8'))
    except FileNotFoundError:
        cfg = {}
    own = rules.get('fixed_brand') if isinstance(rules.get('fixed_brand'), dict) else {}
    merged = {k: v for k, v in cfg.items() if not str(k).startswith('_')}
    merged.update({k: v for k, v in own.items() if not str(k).startswith('_')})
    merged.setdefault('enabled', True)
    keys = [str(k) for k in (merged.get('shanghai_keys') or ['上海', '海派'])]
    txt = theme_text(rules)
    is_sh = any(k in txt for k in keys)
    want = 'shanghai' if is_sh else 'non_shanghai'
    sets = [s for s in (merged.get('sets') or [])
            if str(s.get('when') or '') == want]
    merged.update({'selected': sets, 'theme': want,
                   'reason': ('任务主题含「%s」→ 上海专题' % '、'.join(k for k in keys if k in txt)
                              if is_sh else '任务主题非上海 → 常规任务')})
    rules['fixed_brand'] = merged
    return merged


def load_selection(rules):
    """装载全局选品口径：单件倍率区间 / 可识别品牌白名单 / 定制·入仓优先。

    配置在 assets/selection.json（唯一事实来源），rules.json 里写同名键可临时覆盖；
    配置缺失时全部为空 = 不过滤，不改变旧行为。
    """
    try:
        cfg = json.loads(SELECTION_FILE.read_text(encoding='utf-8'))
    except FileNotFoundError:
        cfg = {}
    p, o = rules['price'], rules['other']

    ir = cfg.get('item_ratio') or {}
    # 2026-12-11 用户拍板：单件倍率硬门槛停用（item_ratio.enabled=false）——目录已做筛选，
    # 倍率仅展示不做门槛。rules.json 显式写 item_ratio_min/max 仍按 rules 生效（单任务临时恢复）。
    if ir.get('enabled', True) is not False:
        for key, val in (('item_ratio_min', ir.get('min')), ('item_ratio_max', ir.get('max'))):
            if p.get(key) is None and val is not None:
                p[key] = float(val)

    # 2026-12-09 固定口径 32：档位市场价硬门槛——每套 Σ市场价 ≥ 档位价(sum_max)×ratio。
    # ratio 默认取 selection.json；rules.price.market_sum_tier_ratio 显式写时优先（设 0/false 关闭）。
    if p.get('market_sum_tier_ratio') is None and cfg.get('market_sum_tier_ratio') is not None:
        p['market_sum_tier_ratio'] = float(cfg['market_sum_tier_ratio'])
    mst_cfg = cfg.get('market_sum_tier') or {}
    for key, val in (('mst_fixed_exempt', mst_cfg.get('fixed_exempt')),
                     ('mst_infinite_budget_max', mst_cfg.get('infinite_budget_max'))):
        if key not in (rules.get('_given_other') or []) and val is not None:
            o[key] = val

    # 用户明确不喜欢的单品（selection.json blacklist.names）——全局硬排除，rules 同名键可本次覆盖
    bl = cfg.get('blacklist') or {}
    if not o.get('blacklist_names'):
        o['blacklist_names'] = list(bl.get('names') or [])

    # 2026-12-16 新默认四档顺序（独家+入仓 → 仅入仓 → 仅独家 → 标品）+ 标品上限，
    # 配置在 selection.json 的 mark_order 块。rules.other 同名键显式写值时优先（走
    # _given_other 判定），否则按配置注入。mark_order_legacy=true 本次回退旧四档。
    mo = cfg.get('mark_order') or {}
    given_sel = set(rules.get('_given_other') or [])
    if 'mark_order_legacy' not in given_sel and o.get('mark_order_legacy') is None:
        o['mark_order_legacy'] = bool(mo.get('v2_default')) is False
    if 'standard_cap_ratio' not in given_sel and o.get('standard_cap_ratio') is None:
        _cap = mo.get('standard_cap_ratio')
        if _cap is not None:
            o['standard_cap_ratio'] = float(_cap)

    marks = cfg.get('marks') or {}
    if not o.get('mark_prefer'):
        o['mark_prefer'] = list(marks.get('prefer') or [])
    if not str(o.get('mark_field') or '').strip():
        o['mark_field'] = marks.get('field') or '备注'
    if not str(o.get('mark_mode') or '').strip():
        o['mark_mode'] = marks.get('mode') or 'tier'
    # 三层优先（用户 2026-11-23）：【定制】【入仓】→ 知名品牌 → 其他产品填充
    if not o.get('mark_tiers'):
        o['mark_tiers'] = list(marks.get('tiers') or [])
    if not o.get('mark_tier_ok'):
        o['mark_tier_ok'] = list(marks.get('tier_ok') or ['S', 'A'])
    if not str(o.get('mark_known_mode') or '').strip():
        o['mark_known_mode'] = marks.get('known_mode') or 'allow_or_tier'
    # 2026-12-02：标记词默认「任一命中」；用户点名「独家+入仓两个标签都有」时
    # 在 rules.other 写 mark_require_all=true，改为「全部命中」。默认 false 向后兼容。
    if o.get('mark_require_all') is None:
        o['mark_require_all'] = bool(marks.get('require_all'))
    if not str(o.get('mark_label') or '').strip():
        o['mark_label'] = str(marks.get('label') or '定制/入仓')

    br = cfg.get('brands') or {}
    if not o.get('brand_allow'):          # rules 里显式写了 brand_allow 就以 rules 为准
        allow = [str(b).strip() for b in (br.get('allow_recognized') or []) if str(b).strip()]
        if br.get('include_house', True):
            allow += [str(b).strip() for b in (br.get('allow_house') or []) if str(b).strip()]
        allow += [str(b).strip() for b in (br.get('shanghai') or []) if str(b).strip()]
        if allow:
            o['brand_allow'] = list(dict.fromkeys(allow))
    o.setdefault('brand_allow_exempt_anchor', True)

    # 锚点品牌放行（用户点名的品牌不能被白名单误杀）
    if o.get('brand_allow') and o.get('brand_allow_exempt_anchor', True):
        fixed_all = list((rules.get('seasonal') or {}).get('fixed_sets') or []) + \
                    list((rules.get('fixed_always') or {}).get('sets') or []) + \
                    list((rules.get('fixed_brand') or {}).get('selected') or [])
        anc = set()
        for e in fixed_all:
            a = e.get('anchor') or {}
            anc |= brands_in_clauses(a.get('match'))
            anc |= brands_in_clauses(a.get('any'))
        if anc:
            o['brand_allow'] = list(dict.fromkeys(list(o['brand_allow']) + sorted(anc)))
            o['brand_allow_anchor'] = sorted(anc)

    rules['brands_shanghai'] = [str(b).strip() for b in (br.get('shanghai') or [])
                                if str(b).strip()]
    # 品牌白名单的归一化键：三层优先的「知名品牌」判定要用（用户 2026-11-23）
    keys = set()
    for b in (o.get('brand_allow') or []):
        keys |= brand_parts(b)
    o['mark_brand_keys'] = sorted(keys)

    # 选品不看链接（用户 2026-11-23）：礼品渠道，不要求有链接、不核京东/淘宝有没有货。
    # 只有 rules.json 里显式写了 other.require_link 时才按本次要求走。
    lk = cfg.get('links') or {}
    if isinstance(lk, dict) and lk and 'require_link' not in (rules.get('_given_other') or []):
        o['require_link'] = bool(lk.get('require'))
    o['link_policy'] = {'require': bool(o.get('require_link')),
                        'verify_public_platform_stock':
                            bool((lk or {}).get('verify_public_platform_stock', False))}

    # 低倍率兜底口径（用户 2026-11-23）：可达倍率 < soft_floor 时改按知名品牌优先 + 出 2 套备选
    lr = {k: v for k, v in (cfg.get('low_ratio') or {}).items() if not str(k).startswith('_')}
    if isinstance(rules.get('low_ratio'), dict):
        lr.update({k: v for k, v in rules['low_ratio'].items() if not str(k).startswith('_')})
    rules['low_ratio'] = lr

    # 最高优先级两条（用户 2026-11-25，与「一个方案一个场景」同档）：
    #   ① 同一方案内性质族不重复（【品名】代表的大类也算）——没有放宽通道；
    #   ② 同一档位展示更多【定制】产品、少出现相同【品名】——定制件数进排序主键，品名复用兜底关闭。
    # rules.json 里显式写了同名键就以 rules 为准（本次特例），否则读 assets/selection.json。
    tp = {k: v for k, v in (cfg.get('top_priority') or {}).items() if not str(k).startswith('_')}
    # FAIL②（2026-12-11）：rules.json 顶层 top_priority 显式键必须覆盖 selection.json
    # 默认值（与 brand_tier 等显式键同一继承语义）。V5 在 rules 顶层写了
    # {"top_priority":{"dual_first_sets":0}}，此前只读 selection.json 的同名块，显式 0
    # 在继承链上断裂 → gen 拿默认 2 起跑、L5 才降 0，meta dump 也印 2，QC 按 2 误判
    # 「前 2 套非双标签」。这也是 V4 观察项「meta dump 取默认值」的真正病灶。
    _tp_rules = {k: v for k, v in (rules.get('top_priority') or {}).items()
                 if not str(k).startswith('_')}
    if _tp_rules:
        tp = {**tp, **_tp_rules}
    given = set(rules.get('_given_other') or [])
    for key, val in (('nature_hard', tp.get('nature_hard')),
                     ('name_unique_hard', tp.get('name_unique_hard')),
                     ('mark_first', tp.get('mark_first')),
                     ('dual_brand_unique', tp.get('dual_brand_unique')),
                     ('dual_brand_tier_first', tp.get('dual_brand_tier_first')),
                     ('mark_weight', tp.get('mark_score_weight'))):
        if key in given or val is None:
            continue
        o[key] = float(val) if isinstance(val, (int, float)) and not isinstance(val, bool) else bool(val)
    if tp.get('dual_brand_scope') is not None and 'dual_brand_scope' not in given:
        o['dual_brand_scope'] = str(tp['dual_brand_scope'])
    if tp.get('dual_first_sets') is not None and 'dual_first_sets' not in given:
        try:
            o['dual_first_sets'] = max(0, int(tp['dual_first_sets']))
        except (TypeError, ValueError):
            pass
    gift = cfg.get('gift') or {}
    if 'gift_only' not in given and isinstance(gift, dict):
        o['gift_only'] = bool(gift.get('enabled', False))
    words = [str(x) for x in (gift.get('words') or GIFT_WORDS) if str(x)] if isinstance(gift, dict) else list(GIFT_WORDS)
    o['gift_words'] = words
    # 装型 pack_type（固定口径 47）：实用装词表从 selection.json 的 practical.words 读；
    # rules.other.practical_words 显式值优先。只是识别用，不启用装型模式——
    # 装型模式由「任一槽位写了 pack_type」触发（见 pack_type_active）。
    prac = cfg.get('practical') or {}
    if not isinstance(prac, dict):
        prac = {}
    if 'practical_words' not in given:
        o['practical_words'] = [str(x) for x in (prac.get('words') or PRACTICAL_WORDS) if str(x)]

    # 礼品装视觉判定：默认随 selection.json 的 gift_visual.mode（2026-12-09 用户拍板升 L1 默认 trial，
    # 全任务生效）；rules.other.gift_visual_mode 显式值优先，写 off 可本次关闭。
    # 清单文件存在时才加载 admit_pids；视觉只补充「礼品装身份」，不放宽任何硬门槛。
    gv = cfg.get('gift_visual') or {}
    if not isinstance(gv, dict):
        gv = {}
    vmode = str(o.get('gift_visual_mode') or gv.get('mode') or 'off').strip().lower()
    vfile = str(o.get('gift_visual_file') or gv.get('result_file') or '').strip()
    negs = [str(x) for x in (gv.get('negative_words') or GIFT_NEGATIVE_WORDS) if str(x)]
    o['gift_visual_mode'] = vmode
    o['gift_visual_file'] = vfile
    o['gift_visual_negative_words'] = negs
    admit = set()
    if vmode != 'off' and vfile:
        vp = Path(vfile)
        if not vp.is_absolute():
            vp = SELECTION_FILE.parent.parent / vp
        try:
            vdata = json.loads(vp.read_text(encoding='utf-8-sig'))
            src_rows = []
            if isinstance(vdata, dict):
                admit = {str(x) for x in (vdata.get('admit_pids') or [])}
                src_rows = vdata.get('records') or []
            elif isinstance(vdata, list):
                src_rows = vdata
            # 种子数据（46 条原始视觉判定）没有 admit_pids：直接走同一套三级漏斗复算，
            # 保证 gift_visual.py 产出的清单与原始判定结果口径一致。
            if not admit and src_rows:
                if str(Path(__file__).resolve().parent) not in sys.path:
                    sys.path.insert(0, str(Path(__file__).resolve().parent))
                import gift_visual
                gcfg = gift_visual.load_config()
                for vr in src_rows:
                    if not isinstance(vr, dict):
                        continue
                    _st, _ok = gift_visual.get_gift_status(vr, {}, gcfg)
                    if _ok and vr.get('pid'):
                        admit.add(str(vr['pid']))
            # 2026-12-13 修复：视觉清单是按 pid 写的，但产品池每次刷新后 pid 会重排，
            #   清单里的 pid 会指向完全无关的产品（实测 25 件准入全部错位：清单写「燕之坊
            #   七彩缤纷礼盒」，运行时 pid 指向「燕之坊小玉米渣」量贩装）→ 随机把非礼盒品
            #   误判成礼品装。改为 pid→品名 双校验：运行时品名必须与清单记录一致才准入。
            _admit_names = {}
            for _vr in (src_rows or []):
                if not isinstance(_vr, dict):
                    continue
                _p = str(_vr.get('pid') or '')
                if _p and _p in admit:
                    _admit_names[_p] = str(_vr.get('name') or '')
            if _admit_names:
                o['gift_visual_admit_names'] = _admit_names
            print('  [礼品装视觉] mode=%s，清单 %s：双信号准入 %d 件（pid+品名双校验）'
                  % (vmode, vp, len(admit)))
        except (OSError, ValueError) as exc:
            print('  [warn] 礼品装视觉清单不可用（%s）：%s；本次不补充捞回' % (vp, exc))
    o['gift_visual_admit_pids'] = admit
    if tp.get('name_max_reuse') is not None and 'name_max_reuse' not in given:
        try:
            o['name_max_reuse'] = int(tp['name_max_reuse'])
        except (TypeError, ValueError):
            pass
    if rules['category'].get('unique_nature') is False:
        o['nature_hard'] = False          # rules 显式关了，以 rules 为准（QC/说明页会写明已关闭）

    rules['selection'] = {'item_ratio_min': p.get('item_ratio_min'),
                          'item_ratio_max': p.get('item_ratio_max'),
                          'brand_allow_count': len(o.get('brand_allow') or []),
                          'brand_allow_anchor': o.get('brand_allow_anchor') or [],
                          'mark_field': o.get('mark_field'),
                          'mark_prefer': o.get('mark_prefer') or [],
                          'mark_require_all': bool(o.get('mark_require_all')),
                          'mark_label': o.get('mark_label'),
                          'mark_tiers': o.get('mark_tiers') or [],
                          'mark_tier_ok': o.get('mark_tier_ok') or [],
                          'link_policy': o.get('link_policy'),
                          'low_ratio': rules['low_ratio'],
                          'top_priority': {'nature_hard': bool(o.get('nature_hard')),
                                           'name_unique_hard': bool(o.get('name_unique_hard')),
                                           'mark_first': bool(o.get('mark_first')),
                                           'mark_weight': float(o.get('mark_weight') or 0),
                                           'name_max_reuse': int(o.get('name_max_reuse') or 1),
                                           'dual_brand_unique': bool(o.get('dual_brand_unique', True)),
                                           'dual_brand_scope': str(o.get('dual_brand_scope') or 'auto'),
                                           'dual_first_sets': int(o.get('dual_first_sets', 2)),
                                           'dual_brand_tier_first': bool(o.get('dual_brand_tier_first', True))},
                          'gift_only': bool(o.get('gift_only')),
                          'gift_words': list(o.get('gift_words') or GIFT_WORDS)}
    return rules['selection']


def is_gift_product(r, rules=None):
    """礼品装口径：品名含礼盒/礼袋/提篮/礼包/福袋/礼之一（单字「礼」可拉回品名只写「XX礼」的真礼盒）。

    2026-12-09：文字肯定/文字否决优先；仅当视觉模式显式开启、且该 pid 在双信号准入清单里，
    才对「文字中性且未被文字否决」的款补充判为礼品装。mode=off 时输出与改动前逐字节一致。
    """
    o = ((rules or {}).get('other') or {})
    words = o.get('gift_words') or GIFT_WORDS
    name = str(r.get('品名') or '')
    if any(w in name for w in words):
        return True
    if any(w in name for w in (o.get('gift_visual_negative_words') or GIFT_NEGATIVE_WORDS)):
        return False
    if str(o.get('gift_visual_mode') or 'off').strip().lower() == 'off':
        return False
    pid = str(r.get('pid') or r.get('_pid') or '')
    if not pid or pid not in (o.get('gift_visual_admit_pids') or set()):
        return False
    # 2026-12-13 修复 pid 错位：准入清单必须「pid + 品名」同时对上才生效。
    #   产品池刷新后 pid 重排会让旧清单指向无关产品（实测 25 件全部错位），
    #   单看 pid 会把量贩装小玉米渣误判成礼盒。品名不符一律不准入。
    _admit_names = o.get('gift_visual_admit_names') or {}
    _want = _admit_names.get(pid)
    if _want and name_key(_want) != name_key(name):
        return False
    return True


def is_practical_product(r, rules=None):
    """实用装判定（固定口径 47）：品名命中 practical_words 任一即实用装。

    礼盒优先——先判 is_gift_product，礼盒大米/礼盒油虽含 kg/L 也归 gift，不落 practical。
    视觉补充不影响实用装判定：实用装靠品名规格词，不走视觉清单。
    """
    if is_gift_product(r, rules):
        return False
    o = ((rules or {}).get('other') or {})
    words = o.get('practical_words') or PRACTICAL_WORDS
    name = str(r.get('品名') or '')
    return any(w in name for w in words)


def _main_quality_score(r, o, field):
    """固定口径 64②：主品资质打分（越小越该当主品）。

    维度排序（用户 2026-12-13 拍板）：独家tag=是（价册权威独家标记）
    > 备注同时含独家+入仓（双标签主推） > 品牌评级 S>A>B > 价格适中。
    价册无销量字段，销量信号暂不可纳入；价格按接近 55 元中位归一，
    避免最贵兜底款被选成主品压预算。
    """
    w = (o or {}).get('main_quality_weights') or {}
    we, wd = float(w.get('exclusive', 0.45)), float(w.get('dual', 0.25))
    wt, wp = float(w.get('tier', 0.20)), float(w.get('price', 0.10))
    bz = str((r or {}).get('备注') or '')
    ex = 0 if str((r or {}).get('_catalog_exclusive_tag')
                  or (r or {}).get('exclusive_tag') or '').strip() == '是' else 1
    dual = 0 if ('独家' in bz and '入仓' in bz) else 1
    _rank = {t: i for i, t in enumerate(
        [str(x).upper() for x in ((o or {}).get('brand_tier_order') or ['S', 'A', 'B'])])}
    tr = _rank.get(str((r or {}).get('_tier') or (r or {}).get('_brand_tier') or '').upper(),
                   len(_rank))
    k = num((r or {}).get(field)) or 0
    pr = min(abs(k - 55.0) / 100.0, 1.0)
    return (we * ex + wd * dual + wt * tr + wp * pr, ex, dual, tr)


def pack_type_of(r, rules=None):
    """返回单件装型：gift 礼盒装 / practical 实用装 / other 两者都不是。"""
    if is_gift_product(r, rules):
        return 'gift'
    if is_practical_product(r, rules):
        return 'practical'
    return 'other'


def pack_type_active(rules):
    """装型模式是否启用：任一槽位（主 slots / 场景 slots / 固定套 slots）写了 pack_type 即启用。

    没写则完全走旧逻辑（gift_only 一刀切），保证历史任务逐字节不变。
    """
    c = (rules or {}).get('category') or {}
    def has(slots):
        return any(str((s or {}).get('pack_type') or '').strip().lower() in PACK_TYPES
                   for s in (slots or []))
    if has(c.get('slots')):
        return True
    if any(has(s.get('slots')) for s in (c.get('scenarios') or [])):
        return True
    sea = (rules or {}).get('seasonal') or {}
    if any(has(x.get('slots')) for x in (sea.get('fixed_sets') or [])):
        return True
    # 常驻/品牌固定套的 slots 已由 load_always_sets/load_brand_sets 合进 rules，
    # 这里补扫其 selected/sets 兜底（它们不在 seasonal 下）；selected 是二选一后的子集。
    fa = (rules or {}).get('fixed_always') or {}
    fb = (rules or {}).get('fixed_brand') or {}
    for entries in (fa.get('sets') or [], fb.get('selected') or [], fb.get('sets') or []):
        if any(has(x.get('slots')) for x in entries):
            return True
    return False


def slot_pack_type(slot):
    """槽位声明的装型，未声明/非法值返回 None（= 不过滤装型）。"""
    v = str((slot or {}).get('pack_type') or '').strip().lower()
    return v if v in PACK_TYPES else None


def known_brand(r, rules):
    """是否「知名品牌」（三层优先的第 1 层）。

    默认 `allow_or_tier`：在白名单内，或品牌评级为 S/A，都算知名。
    白名单已经硬过滤过一遍，所以这一层主要在两个场景起作用：
    ① 某品类只有白牌、槽位被放宽到全品牌时，白牌落在第 2 层（其他产品填充）；
    ② 按评级排序时，把 S/A 排到白名单内的 B/无评级之前。
    想更严（只认评级 S/A，把白名单里的 B 级也降为「其他」）就把 `marks.known_mode`
    设成 `tier_only`；只认白名单设 `allow_only`。
    """
    o = rules['other']
    mode = str(o.get('mark_known_mode') or 'allow_or_tier')
    in_allow = bool(brand_parts(r.get('品牌')) & set(o.get('mark_brand_keys') or []))
    tier = str(r.get('_tier') or r.get('_brand_tier') or '').upper()
    ok = set(str(x).upper() for x in (o.get('mark_tier_ok') or ['S', 'A']))
    in_tier = bool(tier) and tier in ok
    if mode == 'allow_only':
        return in_allow
    if mode == 'tier_only':
        return in_tier
    return in_allow or in_tier


def mark_level(r, rules):
    """选品优先层。2026-12-16 起新默认四档（用户拍板设为默认）：

    0 = 备注同时含【独家】和【入仓】（双标签）；
    1 = 仅含【入仓】；        ← 入仓优先于独家（2026-12-16 新默认）
    2 = 仅含【独家】；
    3 = 标品（既非独家也非入仓，不看品牌知名度）。
    标品件数受 standard_cap_ratio 上限约束（gen DFS/CP-SAT + QC 三端硬约束）。

    rules.other.mark_order_legacy=true 时回退旧四档（2026-12-05）：
    0=双标签 → 1=仅独家 → 2=知名品牌 → 3=其他。此函数被 gen_combo 与
    qc_combo 共同 import，改这里即三端同源，QC 逐件复算与选品同口径。
    """
    o = rules['other']
    marks = o.get('mark_prefer') or []
    tiers = o.get('mark_tiers') or []
    if not marks:
        return 1
    field = o.get('mark_field') or '备注'
    s = str(r.get(field) or '')
    exclusive, warehouse = '独家' in s, '入仓' in s
    four = any(t.get('key') == 'exclusive_warehouse' for t in tiers)
    if four:
        if exclusive and warehouse:
            return 0
        if o.get('mark_order_legacy'):
            # 旧四档（2026-12-05）：仅独家 → 知名品牌 → 其他
            if exclusive:
                return 1
            return 2 if known_brand(r, rules) else 3
        # 新默认（2026-12-16）：仅入仓 → 仅独家 → 标品（入仓优先）
        if warehouse:
            return 1
        if exclusive:
            return 2
        return 3
    hit = (all(m in s for m in marks) if o.get('mark_require_all')
           else any(m in s for m in marks))
    if hit:
        return 0
    if len(tiers) >= 3:
        return 1 if known_brand(r, rules) else 2
    return 1


def tier_count_key(items, n_tiers):
    """逐档件数降序键：先比第 0 档，再比第 1 档……同档件数相同时才比评分。"""
    counts = [0] * n_tiers
    for x in items:
        lv = int(x.get('_mark_level', 1) or 0)
        if 0 <= lv < n_tiers:
            counts[lv] += 1
    return tuple(-n for n in counts)


def dual_brand_tier_key(items, by_pid=None, enabled=True):
    """第0档双标签内部的品牌知名度键（用户 2026-12-05）。

    只数【独家】+【入仓】产品，按 S→A→B→未评级 降序比较；同级品牌数量相同后，
    调用方再比较倍率、价格、热门搭配等原有条件。四档优先级由 tier_count_key 先管，
    因此本键不会让大牌跨档顶替双标签，也不会改变 1.2~3.0 等硬门槛。
    """
    counts = {'S': 0, 'A': 0, 'B': 0, '': 0}
    if not enabled:
        return (0, 0, 0, 0)
    for x in items:
        if isinstance(x, dict):
            r = (by_pid or {}).get(x.get('_pid')) or x
        else:
            r = (by_pid or {}).get(x) or {'_pid': x}
        if int(r.get('_mark_level', 1) or 0) != 0:
            continue
        t = str(r.get('_tier') or r.get('tier') or r.get('_brand_tier') or '').upper()
        counts[t if t in ('S', 'A', 'B') else ''] += 1
    return (-counts['S'], -counts['A'], -counts['B'], -counts[''])


def annotate_marks(rows, rules):
    if not (rules['other'].get('mark_prefer') or []):
        for r in rows:
            r['_mark_level'] = 1
        return 0
    n0 = 0
    for r in rows:
        r['_mark_level'] = mark_level(r, rules)
        n0 += 1 if r['_mark_level'] == 0 else 0
    return n0


def mark_counts(rows):
    """池内三层的件数（0=定制/入仓，1=知名品牌，2=其他），用于日志与说明页自证。"""
    c = {0: 0, 1: 0, 2: 0}
    for r in rows:
        lv = int(r.get('_mark_level', 1) or 0)
        c[lv] = c.get(lv, 0) + 1
    return c


def group_hit(r, g):
    """该行是否属于这个品类组。

    优先用 scope（品类口径）：`category_any` 命中即属于该品类；品类字段不可靠时用
    `member_any` 按品牌/品名补入（如沃隆的坚果礼盒被归在「果类加工品」）；
    `not_any` 剔掉跨品类的误命中（鸭蛋不是肉类休食、坚果麦片不是坚果）。
    旧配置没写 scope 时退回 match_any / match_all。
    """
    sc = g.get('scope')
    if isinstance(sc, dict) and (sc.get('category_all') or sc.get('category_any') or sc.get('member_any')):
        if sc.get('not_any') and any(match_clause(r, x) for x in sc['not_any']):
            return False
        if sc.get('category_all') and all(match_clause(r, x) for x in sc['category_all']):
            return True
        if sc.get('category_any') and any(match_clause(r, x) for x in sc['category_any']):
            return True
        if sc.get('member_any') and any(match_clause(r, x) for x in sc['member_any']):
            return True
        return False
    if g.get('match_all') and not all(match_clause(r, x) for x in g['match_all']):
        return False
    any_c = g.get('match_any') or []
    return any(match_clause(r, x) for x in any_c) if any_c else False


def tier_hit(r, tier):
    brands = [norm_key(b) for b in (tier.get('brands') or []) if str(b).strip()]
    if brands and not (r.get('_brand_keys') or set()) & set(brands):
        return False
    if tier.get('require_all') and not all(match_clause(r, x) for x in tier['require_all']):
        return False
    if tier.get('require_any') and not any(match_clause(r, x) for x in tier['require_any']):
        return False
    if tier.get('exclude_any') and any(match_clause(r, x) for x in tier['exclude_any']):
        return False
    return True


def season_level(r, g):
    """返回该行在某个组里的优先级层：0 = 首选，越大越靠后；等于 len(tiers) 表示没命中任何层。"""
    for i, t in enumerate(g.get('tiers') or []):
        if tier_hit(r, t):
            return i
    return len(g.get('tiers') or [])


def annotate_season(rows, groups):
    """给每行打上 _season_level / _season_group（取命中组里的最优层）。"""
    for r in rows:
        best, best_g = None, ''
        for g in groups:
            if not group_hit(r, g):
                continue
            lv = season_level(r, g)
            if best is None or lv < best:
                best, best_g = lv, g.get('name', '')
        r['_season_level'] = best if best is not None else None
        r['_season_group'] = best_g


def seasonal_narrow(rows, groups):
    """收敛到首选层：某一组内只要存在更优层，就把该组内较差层的候选剔掉。

    调用方只传「已确认该品类真的出现在这个槽位里」的组（见 slot_candidates 的占比闸门），
    所以这里不再判断品类是否出现。
    一行可能同时命中多个组，只有当它在**每个**命中组里都不是最优层时才剔除，
    避免「组 A 想要它、组 B 不想要」时误杀。
    返回 (保留的行, 每组命中情况[用于披露])。
    """
    if not groups:
        return rows, []
    lvl = {}
    info = []
    for g in groups:
        inside = [r for r in rows if group_hit(r, g)]
        if not inside:
            continue
        levels = {r['_pid']: season_level(r, g) for r in inside}
        lvl[g.get('name', '')] = levels
        n_tier = len(g.get('tiers') or [])
        best = min(levels.values())
        cnt = {}
        for v in levels.values():
            cnt[v] = cnt.get(v, 0) + 1
        label = ''
        if best < n_tier:
            label = (g['tiers'][best].get('label') or '')
        info.append({'group': g.get('name', ''), 'best': best, 'counts': cnt,
                     'label': label, 'no_tier0': best > 0, 'fallback': False,
                     'inside': len(inside), 'share': round(len(inside) / max(len(rows), 1), 3),
                     'applied': 'strict'})

    keep = []
    for r in rows:
        mine = [(name, levels[r['_pid']]) for name, levels in lvl.items()
                if r['_pid'] in levels]
        if not mine:
            keep.append(r)
            continue
        bests = {name: min(levels.values()) for name, levels in lvl.items()}
        if any(v == bests[name] for name, v in mine):
            keep.append(r)
    return keep, info


# ---------------- 过滤表达式 ----------------
OPS = ['<=', '>=', '!=', '不含', '=', '<', '>', '含', '在']
NUM_FIELDS = {'代发价', '集采价', '市场价', '京顺代发价', '倍率'}


def parse_clause(clause):
    s = str(clause).strip()
    for op in OPS:
        pos = s.find(op)
        if pos > 0:
            return s[:pos].strip(), op, s[pos + len(op):].strip()
    raise ValueError(f'无法解析过滤条件: {clause!r}（形如「大类 = 大米」「品名 含 坚果」）')


def match_clause(r, clause):
    field, op, val = parse_clause(clause)
    raw = r.get(field)
    if field in NUM_FIELDS:
        a, b = num(raw), num(val)
        if a is None or b is None:
            return False
        return {'<=': a <= b, '>=': a >= b, '<': a < b, '>': a > b,
                '=': abs(a - b) < 1e-9, '!=': abs(a - b) >= 1e-9}.get(op, False)
    s = '' if raw is None else str(raw).replace('\n', '').strip()
    if op == '=':
        return s == val
    if op == '!=':
        return s != val
    if op == '含':
        return val in s
    if op == '不含':
        return val not in s
    if op == '在':
        return s in [x.strip() for x in val.replace('，', ',').split(',')]
    return False


def match_all(r, clauses):
    return all(match_clause(r, c) for c in clauses)


def calc_quote(sp, sum_k, sum_m):
    """建议报价（全局唯一口径，gen 与 QC/披露共用）。

    2026-12-01 修正：用户确认「市场价 6 折」不是其设置，技能旧默认值 0.6 属误设，
    与 2026-11-26 归档经验「别用市场价 6 折算（独家定制倍率 1.6–4.5 会报飞）」冲突。
    新默认 = 成本加成保毛利：报价 = ceil(Σ成本 ÷ (1 − margin_min) ÷ step) × step，
    margin_min 默认 0.15（毛利≥15%），与归档 `ceil(max(档位, Σ代发÷0.85)/5)*5` 一致。
    兼容：规则显式写 quote_ratio 时仍按市场价折价（旧口径，注明）；但报价同时设毛利地板，
    避免市场价虚高把报价顶飞、或市场价实数导致倒挂——取两种口径的较大者。
    quote_fixed 优先级最高（企业福利按人头定价）。
    """
    step = float(sp.get('round_to') or 5) or 5
    if sp.get('quote_fixed'):
        return int(sp['quote_fixed'])
    mm = num(sp.get('margin_min'))
    mm = 0.15 if mm is None else float(mm)
    mm = min(max(mm, 0.0), 0.95)
    floor = float(sum_k) / (1.0 - mm) if mm < 1 else float(sum_k)
    q_margin = int(math.ceil(floor / step) * step)
    if sp.get('quote_ratio') is not None:
        q_market = int(math.ceil(float(sum_m) * float(sp['quote_ratio']) / step) * step)
        return max(q_margin, q_market)
    return q_margin


# ---------------- 载入 ----------------
def load_rules(path, today=None, seasonal_mode=None):
    rules = json.loads(Path(path).read_text(encoding='utf-8'))
    rules.setdefault('name', '产品组合方案')
    p = rules.setdefault('price', {})
    for k, v in (('field', '代发价'), ('sum_min', 0), ('sum_max', 1e9), ('ratio_min', 0),
                 # 2026-12-01：报价默认改成本加成保毛利（margin_min=0.15）；
                 # quote_ratio 默认 None = 未显式指定，不按市场价折价。
                 ('quote_ratio', None), ('round_to', 5), ('margin_min', 0.15),
                 ('market_sum_min', 0), ('market_sum_max', 1e9)):
        p.setdefault(k, v)
    c = rules.setdefault('category', {})
    c.setdefault('slots', [])
    c.setdefault('exclude', [])
    c.setdefault('unique_subcat', True)
    # 用户 2026-11-22：同一个方案里不要有同性质的产品（按品名判定，比大类更准，见 nature_map.py）
    c.setdefault('unique_nature', True)
    o = rules.setdefault('other', {})
    given_other = set(o.keys())          # rules 里显式写过的键（用于判断「本次是否手动覆盖」）
    for k, v in (('brand_tier', ['S', 'A', 'B', '']), ('require_image', True),
                 ('brand_unique_in_set', True), ('name_unique_in_set', True),
                 # 用户 2026-11-24：同一档位（场景）内品牌也尽量不重复——展示更多不同品牌
                 ('brand_unique_across_sets', False), ('brand_unique_scope', ''),
                 ('name_unique_across_sets', True), ('name_max_reuse', 1),
                 # 用户 2026-12-11 可选开关：主品唯一模式。默认关=维持 L0-3 全品名唯一；
                 # 打开后跨套品名唯一只看每套主品（配置首槽/锚点），副品允许跨套复用。
                 # 仅放宽「副品跨套品名唯一」，套内品牌/性质族、跨套品牌上限等硬约束不变。
                 ('main_item_unique_only', False),
                 # 固定口径 62（2026-12-13 用户拍板）：主品智能选择 / 三层角色 / 按场景常开。
                 # 三项默认全关——历史任务逐字节不变；V5 起在礼盒任务里显式开启。
                 # main_item_auto_pick：按「品牌知名度+双标签+价格」打分把最优槽排到主品位，
                 #   价册无销量字段，销量信号暂不纳入；只改槽位排序，不动跨套唯一。
                 ('main_item_auto_pick', False),
                 ('main_score_weights', {'tier': 0.5, 'dual': 0.3, 'price': 0.2}),
                 # role_tier：仅 main_item_unique_only 下生效。main=品名+品牌严格唯一；
                 #   sub=参与品牌上限轮换（品牌分散）、品名放行；other=全放行兜底凑套数。
                 ('role_tier', False),
                 # 固定口径 63①（2026-12-13 用户拍板）：固定套配槽角色继承。
                 #   开三层后，固定套（seasonal.fixed_sets）的配槽常没写 role，三层模式下
                 #   默认 other 全放行 → 坚果/糕点等配品不计品牌唯一、副品复用率飙升。
                 #   fixed_slot_role_inherit=true 时，对未声明 role 的槽按【槽名品类关键词】
                 #   自动补 main/sub/other（坚果/杂粮/肉休食/油/米面=main、糕点/饼干/糖巧=sub、
                 #   乳品/牛奶/酸奶/饮料=other），使固定套配槽也纳入三层唯一性。默认关=零回归。
                 ('fixed_slot_role_inherit', False),
                 # 固定口径 64①（2026-12-13 用户拍板）：槽位角色推断覆盖【所有场景】，
                 #   不再只对固定套生效。默认关=零回归；开了之后主场景/固定套/任意档位
                 #   的槽位都按 role_inherit_kw 自动补 main/sub/other（多 main 自动降 sub）。
                 ('slot_role_inherit_all', False),
                 # 固定口径 64②（2026-12-13 用户拍板）：主品动态分支。
                 #   原口径主品固定绑定「打分最高的槽」（_fb_orig_idx==0），5 套主品必然同源，
                 #   且该槽中选品若是标品（如燕之坊挂面）会顶着主品身份。开后改为：
                 #   每套从【已选中的品】里按资质（独家tag > 独家入仓双标签 > 品牌评级 > 价格）
                 #   动态选一件当主品，并做跨套主品品牌去重——实现一个场景里主品可来自
                 #   不同品类/品牌（大米/调味/杂粮/油皆可当主品）。默认关=零回归。
                 ('main_dynamic_pick', False),
                 # 固定口径 64②配套：要求每套都有一件「品牌未被占用」的独家品可当主品。
                 #   不开时，某套若独家品已被前套占用，主品会落到标品（用户看到的"标品当主品"）。
                 #   默认关=零回归；与 main_dynamic_pick 同开才生效。
                 ('main_require_exclusive', False),
                 # 固定口径 65（2026-12-13 用户发现）：主品单品/品名全局独占。
                 #   现象：某件当上主品后，同一档位别的套又把它当副品用（米面 C01 特诺娜主品
                 #   → C02 副品；零食 C04 德亚主品 → C03/C05 副品），主品稀缺性被稀释。
                 #   开后：一旦某 pid（或同品名不同规格的 _name_key）在某套被定为【主品】，
                 #   其余套一律不得再选该件——主品在整份交付内只出现一次。
                 #   主品 pid 由 pick_sets 统一裁定并写入 cset['main_pid']，gen 输出层沿用，
                 #   避免「枚举时算的主品」与「输出时选的主品」不一致。默认关=零回归。
                 ('main_pid_exclusive', False),
                 # 固定口径 64③：主品动态选择的资质权重（仅 main_dynamic_pick 开启时生效）。
                 ('main_quality_weights', {'exclusive': 0.45, 'dual': 0.25, 'tier': 0.20, 'price': 0.10}),
                 # 固定口径 64④（2026-12-13 用户拍板）：独家品突破礼盒限制。
                 #   礼盒场景（槽 pack_type=gift）下，标记 exclusive_tag=是的【普通装/袋装】产品
                 #   也允许进候选池当主品（如十月稻田丰年臻选、邻家饭香、泰那兰、北大荒四季香），
                 #   非独家普通装仍排除。默认关=零回归。
                 ('exclusive_pass_gift', False),
                 ('role_inherit_kw', {
                     'main': ['坚果', '杂粮', '肉休食', '食用油', '植物油', '油礼', '大米', '小米', '米面', '谷物'],
                     'sub': ['糕点', '饼干', '糖巧', '巧克力', '酥', '蛋糕'],
                     'other': ['乳品', '牛奶', '酸奶', '乳制品', '饮料', '饮品']}),
                 # 固定口径 63②：主品/副品展示排序。items 构造后按角色重排——
                 #   is_main 主品排第一、role=sub 副品第二、其余第三；组内保持枚举原序。
                 #   只改展示顺序，不动选品/唯一性/枚举，默认关=零回归。
                 ('role_item_order', False),
                 # main_item_scene_auto：礼盒场景（pack_type=gift / gift_only / 槽含「礼」）
                 #   且件数≤4 时自动开主品唯一；单品清单/大件数档位不开。显式写过则尊重显式值。
                 ('main_item_scene_auto', False),
                 ('item_max_reuse', 1), ('brand_max_sets', 2),
                 ('max_sets', 8), ('max_sets_total', 0), ('candidate_top', 60),
                 ('priority_brands', []), ('name_unique_scope', 'auto'),
                 ('ratio_cap', 3.5), ('max_eval', 3_000_000), ('min_items', 0), ('max_items', 99),
                 ('require_link', False),
                 # 用户 2026-11-22：优先不同品名/品牌，候选不够时才允许复用（QC 会披露）
                 # 2026-11-25 起「同一档位品名唯一」升为最高优先级：name_unique_hard=True 时
                 # 品名/单品复用兜底整条不生效，宁可少出几套也不出重复品名（见 pick_sets）。
                 ('reuse_fallback', True), ('reuse_relax_from', 3),
                 ('name_max_reuse_fallback', 2), ('item_max_reuse_fallback', 2),
                 ('name_unique_hard', True),
                 # 用户 2026-11-30：跨方案挑选时优先覆盖还没出现过的品牌——每个品牌尽量只出 1~2 套。
                 # brand_max_sets=2 是软目标（优先满足）：礼盒定制款在某些槽位只有 1~2 个品牌时，
                 # 硬封顶会把套数砍光，所以默认 brand_cap_hard=False 允许不够时放宽，
                 # 靠 brand_cover_first 排序保证「先轮换新品牌、后复用」，重点覆盖定制品牌。
                 ('brand_cap_hard', False), ('brand_cover_first', True),
                # 用户 2026-12-05：默认只要礼盒/礼袋/提篮/礼包/福袋；2026-12-09 追加单字「礼」；
                # selection.json 的 gift.enabled 默认开启，rules 显式 false 可本次关闭。
                 ('gift_only', False),
                 # 2026-12-09 用户拍板：固定套预算跟随档位——默认开。每个有 tier 的场景档位
                 # 各展开一组固定套，预算跟随档位区间、并入对应档位工作表；写 false 回退旧机制
                 # （各 assets json 写死价 + 独立「固定套」档）。锚点品牌硬要求不变。
                 ('fixed_sets_price_follow', True),
                 # 2026-12-10 优化1：固定套「并入档位工作表」与「预算跟随档位」解耦。
                 # fixed_sets_merge_tier 只决定 legacy 模式（price_follow=false 或无 tier 场景）
                 # 下固定套落哪张表——默认 true=按条目 tier / sheet_map / 档位标签数值距离
                 # 派生并入对应档位表（预算仍按 assets json 原配置价，不跟随）；false 才独立
                 # 「固定套」档。follow 模式维持逐档展开、逐档跟随，不受本开关影响。
                 ('fixed_sets_merge_tier', True), ('fixed_sets_sheet_map', {}),
                 # 2026-12-10 优化2：品类槽位条件防呆（固定口径 39）。normalize 默认开，
                 # 死条件闸门默认 abort（可 warn/off）；CLI --dead-slot-guard 可覆盖。
                 ('slot_cond_normalize', True), ('dead_slot_guard', 'abort'),
                 ('gift_words', list(GIFT_WORDS)), ('dual_first_sets', 2),
                 # 2026-12-11 装型 pack_type（固定口径 47）：实用装品名词表。
                 # 装型模式本身由槽位声明触发，本词表只用于识别 practical。
                 ('practical_words', list(PRACTICAL_WORDS)),
                 # 2026-12-06：预算贴近度。默认 None = 旧口径（向区间中点靠）；
                 # rules.other.budget_util_weight > 0 时改成「合计越贴近档位上限越优先」，
                 # 替换原 0.15 的 near 权重，不叠加、不影响其它任务的默认输出。
                 ('budget_util_weight', None),
                 # 2026-12-11 降级放宽阶梯（fallback relax ladder）：默认开，容差 6%。
                 # 实出不足配额（含 0 套）时按 L1~L5 逐级放宽并重新枚举，补齐即停；
                 # L6（跨套复用）默认不在阶梯里，rules/CLI 显式列出才执行。
                 # 三条最高优先级与单件倍率/白名单/售罄过滤任何一级都不碰。
                 ('fallback_relax', True), ('fallback_ladder', 'L1,L2,L4,L5,L7'),
                 ('fallback_tolerance', 0.06),
                 # 2026-12-05：四档优先级不变，第0档双标签内部先按品牌知名度 S>A>B，
                 # 同级内再比倍率/价格/搭配条件。selection.json 可全局覆盖，rules 可本次覆盖。
                 ('dual_brand_tier_first', True),
                 # 用户 2026-12-02：一套里的品牌优先同一知名度等级（S/A/B）；
                 # 该级凑不出时按 S→A→B→自由搭配 逐级回退。默认关，rules 显式开。
                 ('brand_tier_group', False), ('brand_tier_order', ['S', 'A', 'B']),
                 # 用户 2026-12-04：本次「不按价格倍率排，双标签产品按高等级知名品牌优先」。
                 # 打开后，候选截断/打分/最终排序三处都改按品牌等级 S>A>B 主导，倍率退出排序键。
                 # 默认关——不影响其它任务的历史口径。
                 ('rank_by_brand_tier', False),
                 # 用户 2026-11-25：同一档位展示更多【定制】产品——定制件数进排序主键
                 ('mark_weight', 0.30), ('mark_first', True),
                 # 用户 2026-11-25：性质族去重是最高优先级，没有放宽通道
                 ('nature_hard', True),
                 # 全局选品口径（assets/selection.json 会填，rules 里写了就以 rules 为准）
                 ('brand_allow', []), ('brand_allow_anchor', []),
                 ('mark_field', '备注'), ('mark_prefer', []), ('mark_mode', 'tier'),
                 # 用户 2026-11-23：【定制】【入仓】→ 知名品牌 → 其他，三层优先
                 ('mark_tiers', []), ('mark_tier_ok', ['S', 'A']),
                 ('mark_known_mode', 'allow_or_tier'),
                 # 用户 2026-11-23：选品不看链接（礼品渠道，不核京东/淘宝有货）
                 ('link_policy', {})):
        o.setdefault(k, v)
    # 固定口径 62③：按场景常开主品唯一。用户没显式写过 main_item_unique_only 时，
    # 礼盒场景（槽位 pack_type=gift / 品名含礼 / gift_only）且每套≤4件 → 自动开启。
    # 单品清单、大件数档位（>4件）不开，避免误伤。显式值一律尊重。
    if 'main_item_unique_only' not in given_other and o.get('main_item_scene_auto'):
        _all_slots = [s for s in c.get('slots') or []]
        for _sc in c.get('scenarios') or []:
            _all_slots += list(_sc.get('slots') or [])
        _gift = bool(o.get('gift_only'))
        _max_cnt = 0
        for _s in _all_slots:
            if str(_s.get('pack_type') or '') == 'gift':
                _gift = True
            _max_cnt = max(_max_cnt, int(_s.get('count_max') or _s.get('count', 1)))
            for _cond in (_s.get('any') or []) + (_s.get('all') or []):
                if '礼' in str(_cond):
                    _gift = True
        if _gift and 0 < _max_cnt <= 4:
            o['main_item_unique_only'] = True
            o['_main_unique_auto_opened'] = True
    rules['_given_other'] = sorted(given_other)
    if not c['slots'] and not c.get('scenarios'):
        raise SystemExit('rules.category.slots 为空：至少定义一个必选品类槽位'
                         '（多场景用 category.scenarios[].slots）')
    if c.get('scenarios'):
        for i, s in enumerate(c['scenarios'], 1):
            if not s.get('slots'):
                raise SystemExit(f'category.scenarios 第 {i} 个场景'
                                 f'「{s.get("name") or "未命名"}」没写 slots')
    if str(o.get('name_unique_scope') or 'auto') not in ('run', 'scenario', 'tier', 'auto'):
        raise SystemExit('other.name_unique_scope 只能是 auto（默认）、'
                         'run（整份唯一）、scenario（同场景内唯一）或 tier（同工作表内唯一）')
    load_seasonal(rules, today=today, mode=seasonal_mode)
    load_always_sets(rules)
    load_brand_sets(rules)
    load_selection(rules)
    load_date_prefer(rules, today=today)
    # 2026-12-12 多节日特化：两项软加分配置，缺省关闭（weight=0 / enabled=false）
    load_tier_index(rules)
    load_category_brand_map(rules)
    # 2026-12-12 品类品牌索引：默认打开，场景→品类→品牌→产品检索加速
    load_brand_index(rules)
    # 2026-12-15 固定口径 67：结构配比模板（默认关闭，写了 proportion_template 才生效）
    load_proportion_template(rules)
    load_scene_cluster(rules)
    # 2026-12-16 固定口径 72：预算贴满（默认关，zero-regression）
    # 用户可写 rules.other.budget_fill_min_ratio（如 0.95 = Σ集采≥档位价95%）。
    # 只加严不放松：派生 sum_min = max(手填 sum_min, round(sum_max × ratio, 2))，
    # 且受 sum_max 封顶。软开关 budget_util_weight 排位在 cset_order 末位、翻不了盘，
    # 故贴满必须用这个硬下限实现。未配置时完全不动，历史 golden 逐字节不变。
    load_budget_fill_min(rules)
    return rules


def load_budget_fill_min(rules):
    """固定口径 72：把预算贴满比例派生为 price.sum_min 硬下限（默认关闭）。

    设计要点（2026-12-16 用户质疑「方案没贴着 260 做」后固化）：
    - 只加严：手填 sum_min 已经更高时保留手填值；ratio 不会把预算抬过 sum_max。
    - 多场景按各自场景 price.sum_max 派生（场景块在 block_rules 里合并），
      这里先派生全局；场景显式 sum_min 仍在 block_rules 里取 max，互不冲突。
    - 留痕在 price._budget_fill_min，QC 与说明页按同一字段复算披露。
    """
    o = rules.setdefault('other', {})
    ratio = num(o.get('budget_fill_min_ratio'))
    if ratio is None or float(ratio) <= 0:
        return
    ratio = float(ratio)
    p = rules.setdefault('price', {})
    smax = num(p.get('sum_max'))
    if smax is None or smax >= 1e8:
        return
    floor = round(float(smax) * ratio, 2)
    hand = num(p.get('sum_min')) or 0.0
    new_min = max(hand, min(floor, float(smax)))
    p['sum_min'] = new_min
    p['_budget_fill_min'] = {'enabled': True, 'ratio': ratio,
                             'tier_price': float(smax), 'floor': floor,
                             'hand_min': hand, 'effective': new_min}


def load_scene_cluster(rules):
    """装载场景簇口径（用户 2026-11-24，优先级最高）：一个方案只服务一个场景。

    配置在 assets/scene.clusters.json；rules 里写 `scene_cluster` 或
    `category.unique_scene: false` 可临时覆盖本次。缺文件时 enabled 保持 True 但
    簇表为空 → 判定全部落空，等于不约束（不会把任务跑崩）。
    """
    conf = rules.setdefault('scene_cluster', {})
    if not isinstance(conf, dict):
        conf = rules['scene_cluster'] = {}
    try:
        cfg = json.loads(SCENE_CLUSTER_FILE.read_text(encoding='utf-8'))
    except FileNotFoundError:
        cfg = {}
    conf.setdefault('enabled', bool(cfg.get('enabled', True)))
    conf.setdefault('default_mode', cfg.get('default_mode') or 'single')
    if rules.get('category', {}).get('unique_scene') is False:
        conf['enabled'] = False
    return rules


def load_pool(path):
    """pandas 装载 + 数值规整；无 pandas 时用 json 逐行读，输出结构一致"""
    if pd is not None:
        print(f'装载引擎: pandas {pd.__version__}')
        df = pd.read_json(path, lines=True, dtype=False)
        for col in NUM_COLS:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors='coerce')
        raw = df.to_dict('records')
    else:
        print('装载引擎: 标准库 json（未检测到 pandas，结果与 pandas 路径一致）')
        raw = [json.loads(l) for l in open(path, encoding='utf-8')]

    out = []
    for r in raw:
        r = dict(r)
        for col in NUM_COLS:
            r[col] = num(r.get(col))
        r['倍率'] = (r['市场价'] / r['代发价']) if (r.get('市场价') and r.get('代发价')) else 0.0
        r['_pid'] = str(r.get('_pid') or '')
        r['_subcat'] = subcat(r)
        r['_name_key'] = name_key(r.get('品名'))
        r['_brand_keys'] = brand_parts(r.get('品牌'))
        r['_season_level'] = None
        r['_season_group'] = ''
        r['_tier'] = str(r.get('_brand_tier') or '')
        out.append(r)
    # 性质族标注（_nature / _nature_label / _nature_src）：同一方案内不放同性质产品
    nature_map.annotate(out)
    return out


def build_candidates(rows, rules, brand_filter=True):
    """brand_filter=False 只关掉品牌白名单（其余门槛照旧），给「白名单把某槽位清空」的兜底用。"""
    p, o, c = rules['price'], rules['other'], rules['category']
    field = p['field']
    # 没有评级表时 _brand_tier 全为空，品牌层级过滤会误杀所有候选 → 自动跳过
    tier_set = set(o['brand_tier'])
    if tier_set and not any(r['_tier'] for r in rows):
        print('  [warn] 产品池无品牌评级（未传 --rating），已跳过 brand_tier 过滤')
        o['brand_tier'] = []
    # 单件倍率硬门槛 + 可识别品牌白名单（用户 2026-11-22 口径，不参与放宽）
    # 2026-12-11 用户拍板两项调整：
    #   ① item_ratio.enabled=false 时倍率门槛停用（目录已做筛选，仅计算展示）；
    #      rules.price 显式写 min/max 仍生效（单任务临时恢复）。
    #   ② brands.open_all=true 时白名单不再剔除（日志披露）；白名单结构保留，
    #      品牌知名度 S/A/B 评级与四档优先排序不受影响（它们是排序优先级，不是准入门槛）。
    rlo, rhi = num(p.get('item_ratio_min')), num(p.get('item_ratio_max'))
    ratio_on = item_ratio_enabled(p)
    if not ratio_on:
        rlo = rhi = None
    open_all = brands_open_all()
    allow = {norm_key(b) for b in (o.get('brand_allow') or []) if str(b).strip()}
    # 用户 2026-11-27：备注写了「库存售罄后下架 / 库存售完下架」的产品一律不用。
    # 全局硬排除，写在代码里，rules.json / 场景块 / 偏好模式都覆盖不了，也不受 brand_filter 影响。
    soldout_words = ("库存售罄后下架", "库存售完下架", "售罄后下架", "售完下架")
    # 2026-12-16 用户点名禁售（代码层硬排除，rules 覆盖不了）：
    # 备注含「售完即止」、品名含「每日缤纷枣795g」一律不用。这里写死默认常量兜底，
    # selection.json 的 blacklist.extra_exclude 可再补充同类词（只增不减），不读 rules。
    _excl_note = ("售完即止",) + tuple(
        str(x) for x in ((SELLOUT_EXCLUDE.get('note_contains') or [])) if str(x).strip())
    _excl_name = ("每日缤纷枣795g",) + tuple(
        str(x) for x in ((SELLOUT_EXCLUDE.get('name_contains') or [])) if str(x).strip())
    # 用户 2026-12-06：点名不喜欢的单品全局硬排除（品名归一化精确匹配，配置在 selection.json）
    black_names = {norm_key(x) for x in (o.get('blacklist_names') or []) if str(x).strip()}
    # 用户 2026-12-05：默认只要礼盒/礼袋/提篮/礼包/福袋（2026-12-09 追加单字「礼」），纯散装/罐装/袋装剔除。
    # rules.other.gift_only=false 可本次关闭；词表可由 selection.json 的 gift.words 配置。
    gift_words = tuple(o.get('gift_words') or GIFT_WORDS)
    gift_only = bool(o.get('gift_only'))
    # 固定口径 47：装型模式由任一槽位声明 pack_type 触发。装型模式下不再全局一刀切
    # 剔实用装——礼盒/实用/其他都进池、逐行打 _pack_type，交给槽位级 pack_type 过滤。
    # 没声明 pack_type 的历史任务 gift_only 逻辑逐字节不变。
    pack_active = pack_type_active(rules)
    global_gift_filter = gift_only and not pack_active
    visual_on = str(o.get('gift_visual_mode') or 'off').strip().lower() != 'off'
    # 固定口径 57（2026-12-12 用户明确）：代发价 > 市场价（价格倒挂，如皇冠丹麦曲奇
    # 368g 市场38.9/代发42.0）全局硬排除，写在代码里，rules.json / 场景块 / 白名单 /
    # 倍率门槛（即便停用）都覆盖不了，与售罄下架同层。用行内真实价格判定，不依赖目录标记。
    n_inverted = 0
    n_lo = n_hi = n_brand = n_soldout = n_gift = n_black = n_visual = n_excl = 0
    base = []
    for r in rows:
        if any(w in str(r.get("备注") or "") for w in soldout_words):
            n_soldout += 1
            continue
        # 2026-12-16 用户点名禁售（代码层硬排除）：备注含「售完即止」或品名含
        # 「每日缤纷枣795g」一律剔除，rules 覆盖不了，与售罄下架同层。
        if (any(w in str(r.get('备注') or '') for w in _excl_note)
                or any(w in str(r.get('品名') or '') for w in _excl_name)):
            n_excl += 1
            continue
        _mk, _df = num(r.get('市场价')), num(r.get('代发价'))
        if _mk is not None and _df is not None and _df > _mk + 1e-9:
            n_inverted += 1
            continue
        if black_names and norm_key(r.get('品名')) in black_names:
            n_black += 1
            continue
        if pack_active:
            r['_pack_type'] = pack_type_of(r, rules)
        if global_gift_filter and not is_gift_product(r, rules):
            n_gift += 1
            continue
        if o['require_image'] and not str(r.get('产品图片') or '').startswith('ID_'):
            continue
        if not num(r.get(field)) or not num(r.get('市场价')):
            continue
        if o.get('require_link') and not str(r.get('链接') or '').startswith('http'):
            continue
        if o['brand_tier'] and r['_tier'] not in o['brand_tier']:
            continue
        if any(match_clause(r, ex) for ex in c['exclude']):
            continue
        if rlo is not None and (r['倍率'] or 0) < rlo - 1e-9:
            n_lo += 1
            continue
        if rhi is not None and (r['倍率'] or 0) > rhi + 1e-9:
            n_hi += 1
            continue
        if brand_filter and allow and not ((r.get('_brand_keys') or set()) & allow):
            n_brand += 1
            if not open_all:
                continue
        base.append(r)
    if brand_filter and not ratio_on:
        print('  单件倍率门槛已停用（selection.json item_ratio.enabled=false，目录筛选口径）：'
              '仅计算展示，不剔除')
    if brand_filter and (rlo is not None or rhi is not None):
        print('  单件倍率门槛 %s~%s：剔除低于下限 %d 件、高于上限 %d 件'
              % ('-' if rlo is None else '%.2f' % rlo,
                 '-' if rhi is None else '%.2f' % rhi, n_lo, n_hi))
    if allow and brand_filter:
        if open_all:
            # 2026-12-11 用户拍板白名单全量开放：白名单结构保留供知名度评级/四档排序，
            # 不再做准入剔除；池内本就全在白名单内时保持沉默（输出与改造前逐字节一致）。
            if n_brand:
                print('  白名单已全量开放（2026-12-11 用户拍板），未做品牌剔除：'
                      '池内白名单外 %d 件全部放行（品牌知名度评级/四档优先仍生效）' % n_brand)
        else:
            print('  可识别品牌白名单（%d 个品牌，另加固定套锚点品牌 %s）：剔除 %d 件'
                  % (len(allow), '/'.join(o.get('brand_allow_anchor') or []) or '无', n_brand))
    if n_soldout:
        print('  库存售罄/售完下架产品（全局硬排除）：剔除 %d 件' % n_soldout)
    if n_excl:
        print('  用户点名禁售产品（全局硬排除：备注含售完即止 / 品名含每日缤纷枣795g）：'
              '剔除 %d 件' % n_excl)
    if n_inverted:
        print('  价格倒挂产品（代发价>市场价，全局硬排除，固定口径57）：剔除 %d 件' % n_inverted)
    if n_black:
        print('  用户点名不喜欢单品（全局硬排除）：剔除 %d 件' % n_black)
    if pack_active:
        from collections import Counter
        pc = Counter(r.get('_pack_type') for r in base)
        print('  装型模式（pack_type，槽位级过滤已启用）：候选池礼盒 %d / 实用 %d / 其他 %d 件'
              '（不再全局剔除，按各槽位 pack_type 取用）'
              % (pc.get('gift', 0), pc.get('practical', 0), pc.get('other', 0)))
    elif gift_only:
        line = ('  礼品装口径（默认开启，品名含 %s）：剔除纯散装/罐装/袋装 %d 件，留 %d 件'
                % ('/'.join(gift_words), n_gift, len(base)))
        if visual_on:
            # 只数最终进候选池的：文字中性但靠双信号清单捞回，且已过全部硬门槛
            n_visual = sum(1 for r in base
                           if not any(w in str(r.get("品名") or "") for w in gift_words))
            line += '，视觉补充捞回 %d 件' % n_visual
        print(line)
    # 粮油标记（固定口径 66，2026-12-14）：供场景级粮油金额占比带剪枝。
    # 纯计算、不改变候选集；不配 staple_share_min/max 的场景完全不受影响。
    _cw = o.get('staple_class_words')
    _nt = o.get('staple_natures')
    for r in base:
        r['_staple'] = staple_flag(r, _cw, _nt)
    return base


# 死条件诊断（2026-12-10，固定口径 36）：品类条件在全池 0 命中 → 打一行 warn。
# 纯可观测性增强、零选品影响：只诊断品类字段、只在 0 命中时打、按 clause 文本模块级去重
# （同一条整份运行只 warn 一次）。绝不改变 rows / 候选 / L0 行为。
_DEAD_SLOT_WARNED = set()
_DEAD_SLOT_FIELDS = {'产品分类', '大类', '性质族', '内含性质族'}
_FULL_ACTIVE_POOL = []  # 全活跃池引用（gen 入口注入），供死条件诊断按"价册全池"口径统计


def _warn_dead_slot_clauses(slot, base0):
    """对 any / match 里的品类条件逐条在筛选前的 base0 上数命中；0 命中打 warn。

    match（AND）里一条死 = 整槽死，所以同样诊断。价格/备注/品名/品牌等非品类字段不碰。
    """
    for key in ('match', 'any'):
        for clause in (slot.get(key) or []):
            try:
                fld, _op, _val = parse_clause(clause)
            except (ValueError, TypeError):
                continue
            if fld not in _DEAD_SLOT_FIELDS:
                continue
            if clause in _DEAD_SLOT_WARNED:
                continue
            if any(match_clause(r, clause) for r in (_FULL_ACTIVE_POOL or base0)):
                continue  # 非零命中不打扰（全池优先，未被 gen 注入时回退 base0）
            _DEAD_SLOT_WARNED.add(clause)
            print('  [warn] 槽位「%s」的 %s 条件「%s」在价册全池 0 款命中——疑似死条件'
                  '（该字段取值对不上价册）。请核对产品分类/大类真实取值（见 references/schema.md），'
                  '例如「产品分类 = 肉制品」应为「产品分类 含 肉制品卤味」或'
                  '「大类 含 肉及肉制品/熟肉制品/牛肉制品」'
                  % (slot.get('name') or '', key, clause))


def slot_rows(base, slot, field, rules=None):
    """按槽位条件筛出候选行（match AND / any OR / 排除 / 价格区间 / 装型 pack_type）。

    `exclude_any` 是槽位级排除（2026-11-22 加）：固定套的「周黑鸭常温款」需要在锚点槽位里
    排掉锁鲜/冷藏，但不能把同一套里别的槽位也一起排掉，所以放在槽位而不是场景身上。
    `pack_type`（固定口径 47）是槽位级装型过滤：gift 只留礼盒、practical 只留实用装；
    any 或未声明不过滤（未声明的历史槽位逐字节不变）。
    """
    base0 = base  # 死条件诊断用：筛选前的原始 base（固定口径 36，避免被逐条收窄后误判）
    rows = base
    pt = slot_pack_type(slot)
    # 固定口径 64④：独家品突破礼盒限制——礼盒槽里，exclusive_tag=是 的普通/袋装产品
    #   也放行（用户 2026-12-13：米面粮油独家产品可参与，不该被"礼"字挡在池外）。
    #   非独家普通装仍被排除，礼盒装照旧。默认关=零回归。
    #   品类白名单 exclusive_pass_gift_scope：避免 5L 桶装油/大桶调味借"独家"混进礼品方案，
    #   只对点名品类（大米/杂粮/米面等主粮）放行；空=不限制。
    _ex_pass = bool((rules or {}).get('other', {}).get('exclusive_pass_gift'))
    _ex_scope = [str(x) for x in ((rules or {}).get('other', {}).get('exclusive_pass_gift_scope') or [])]
    def _ex_ok(r):
        if not _ex_pass:
            return False
        if str(r.get('_catalog_exclusive_tag') or r.get('exclusive_tag') or '').strip() != '是':
            return False
        if _ex_scope:
            # 只按【大类】匹配：品名匹配会误伤——「海天物理鲜榨玉米油5L」品名含"玉米"，
            #   但大类是植物油，不应借独家混进礼品方案（2026-12-13 实测踩坑）。
            _big = str(r.get('大类') or '')
            return any(_k in _big for _k in _ex_scope)
        return True
    if pt == 'gift':
        rows = [r for r in rows if is_gift_product(r, rules) or _ex_ok(r)]
    elif pt == 'practical':
        rows = [r for r in rows if is_practical_product(r, rules)]
    if slot.get('match'):
        rows = [r for r in rows if match_all(r, slot['match'])]
    if slot.get('any'):
        rows = [r for r in rows if any(match_clause(r, x) for x in slot['any'])]
    ex = slot.get('exclude_any') or slot.get('exclude') or []
    if ex:
        rows = [r for r in rows if not any(match_clause(r, x) for x in ex)]
    if slot.get('max_price') is not None:
        rows = [r for r in rows if num(r.get(field)) is not None and num(r[field]) <= slot['max_price']]
    if slot.get('min_price') is not None:
        rows = [r for r in rows if num(r.get(field)) is not None and num(r[field]) >= slot['min_price']]
    # 槽位级单位成本（固定口径 66，2026-12-14）：unit_price_max / unit_price_min 按元/L、元/kg 卡。
    # 不配则完全跳过，历史任务零回归。
    if slot.get('unit_price_max') is not None or slot.get('unit_price_min') is not None:
        rows, _up_stat = apply_unit_price(rows, slot, field)
        slot['_unit_price_stat'] = _up_stat
    _warn_dead_slot_clauses(slot, base0)  # 纯日志，不影响 rows
    return rows


def slot_candidates(base, slot, rules, groups=None, strict=False):
    """返回 (收敛后候选, 未收敛候选, 收敛情况)。收敛必须在 top-N 截断之前做，
    否则首选款因倍率偏低被截掉，等于规则白写。

    「品类出现才优先」在这里落地：先算该槽位候选里每个品类组的占比，
    占比 ≥ min_share（默认 0.5）才认为这个槽位就是该品类，才收敛到首选款；
    占比不足（如「任意搭配件」这种混合槽位）或该品类根本没出现，则该组不干预。
    """
    field = rules['price']['field']
    rows = slot_rows(base, slot, field, rules)
    rows_all = rows
    need = max(1, int(slot.get('count', 1)))

    # 四档优先（用户 2026-12-05）：双标签 → 仅独家 → 知名品牌 → 其他。
    # 最优档够件数就只用最优档；不够才纳入下一档补齐。收敛在 top-N 之前，逐槽位留痕。
    mark_on = (bool(rules['other'].get('mark_prefer'))
               and str(rules['other'].get('mark_mode') or 'tier') == 'tier')
    n_tiers = len(rules['other'].get('mark_tiers') or [])
    mark_stat = {'enabled': mark_on, 'pool': len(rows_all), 'marked': 0, 'mid': 0,
                 'narrowed': False, 'narrowed_level': None, 'level_counts': {}}
    # 2026-12-12 修复 l7_relax NameError：原定义在下方 if mark_on and rows 分支内，
    # 当四档优先关闭(mark_on=False)时未定义，而 l7_budget_fill 在函数末尾无条件引用它 → NameError。
    # 这里前置初始化为 False（不进 L7 补位），保持历史口径不变；分支内再按 slot 标记覆盖。
    l7_relax = False
    if mark_on and rows:
        level_counts = mark_counts(rows)
        mark_stat['level_counts'] = level_counts
        mark_stat['marked'] = level_counts.get(0, 0)
        mark_stat['mid'] = sum(level_counts.get(i, 0)
                               for i in range(1, max(1, n_tiers - 1)))
        # 找到「累计到该档刚好够件数」的最高优先档；全池同档时无需收敛。
        # L7（2026-12-11，须显式授权）：非首槽 _fb_l7_relax 时只保留四档排序、
        # 跳过收敛截断——允许仅入仓/知名款入选补位，首槽/主槽不受影响。
        l7_relax = bool(slot.get('_fb_l7_relax'))
        cumulative = 0
        for lv in range(max(1, n_tiers)):
            cumulative += level_counts.get(lv, 0)
            if cumulative >= need:
                if cumulative < len(rows):
                    if l7_relax:
                        mark_stat['l7_relaxed'] = True
                        mark_stat['l7_would_level'] = lv
                    else:
                        rows = [r for r in rows
                                if int(r.get('_mark_level', 1) or 0) <= lv]
                        mark_stat['narrowed'] = True
                        mark_stat['narrowed_level'] = lv
                break

    pref, pref_any = slot.get('prefer') or [], slot.get('prefer_any') or []

    def hit(r):
        if pref and not match_all(r, pref):
            return False
        if pref_any and not any(match_clause(r, x) for x in pref_any):
            return False
        return bool(pref or pref_any)

    top = int(slot.get('top') or rules['other']['candidate_top'])

    # 用户 2026-12-04：双标签产品按高等级知名品牌优先，不再按价格倍率排。
    # 只在本任务开关打开时改排序键，倍率退出；默认仍按倍率，历史任务不受影响。
    rank_tier = bool(rules['other'].get('rank_by_brand_tier'))
    dual_tier_first = bool(rules['other'].get('dual_brand_tier_first', True))
    # 2026-12-12 品类品牌索引开关（默认开）；经 block_rules 第四键透传到 sub
    brand_index_cfg = rules.get('brand_index') or {}
    def take(seq):
        seen, uniq = set(), []
        if rank_tier:
            # 可选旧口径：全套品牌等级主导（固定口径21），本次显式打开才生效。
            seq = sorted(seq, key=lambda x: (0 if hit(x) else 1,
                                            int(x.get('_mark_level', 1) or 0),
                                            -TIER_PTS.get(str(x.get('_tier') or '').upper(), 0.3),
                                            str(x.get('品名') or ''),
                                            catalog_order_rank(x)))
        elif dual_tier_first:
            # 2026-12-08 用户明确：主选品目录就是优先级表，方案第一时间按目录行序取货。
            # 硬约束命中与四档不变；同档内目录行序（双标签→仅独家→其他→品牌知名度→性价比）主导，
            # 倍率退为目录未覆盖时的兜底。
            # 2026-12-12 品类品牌索引（默认开）：在同档内、dual_tier(口径23)之后、
            # catalog_order_rank(口径30)之前插入品牌级分层键——独家品牌→入仓品牌→知名→其他，
            # 同档级内命中件数多者优先。必须在 catalog_order_rank 之前，否则它是全序唯一键、
            # 排其后的键永远拿不到决定权（老 category_brand_map『开关无效』即此因）。
            # 零硬约束影响：不改 _mark_level、不硬过滤、不动四档收敛/售罄/白名单/品名唯一。
            bi_on = bool(brand_index_cfg.get('active'))
            def bi_key(x):
                if not bi_on:
                    return (3, 0)
                return (int(x.get('_brand_index_tier', 3) or 3),
                        -(int(x.get('_brand_index_hits', 0) or 0)))
            seq = sorted(seq, key=lambda x: (0 if hit(x) else 1,
                                            int(x.get('_mark_level', 1) or 0),
                                            dual_brand_tier_key([x], enabled=True),
                                            bi_key(x),
                                            catalog_order_rank(x),
                                            -(x['倍率'] or 0)))
        else:
            seq = sorted(seq, key=lambda x: (0 if hit(x) else 1,
                                            int(x.get('_mark_level', 1) or 0),
                                            catalog_order_rank(x),
                                            -(x['倍率'] or 0)))
        for r in seq:
            if r['_pid'] in seen:
                continue
            seen.add(r['_pid'])
            r['_pref'] = hit(r) or bool(r.get('_pref'))
            uniq.append(r)
        return uniq[:top]

    # L7 补位（2026-12-11，须显式授权）：非首槽解除四档收敛后，候选主体仍按
    # 四档排序 + top-N 截断；但若触发条件是「收敛后最低可凑价 > 预算上限」，
    # top-N 里最便宜的款可能仍高于预算——这里把池内比 top-N 最低价更便宜的
    # 低价款（多为仅入仓/知名单标签款）按四档序追加进候选尾部（去重、留痕
    # l7_extra）。追加款只在预算需要时才被选中补位，高档位组合照常优先。
    def l7_budget_fill(cands):
        if not (l7_relax and cands):
            return cands
        cids = {c['_pid'] for c in cands}
        cur_min = min((num(c.get(field)) for c in cands
                       if num(c.get(field)) is not None), default=None)
        if cur_min is None:
            return cands
        # FAIL③（2026-12-11）：补位款必须与主候选链过同一道单件倍率硬门槛
        # （item_ratio_min~max，口径与 build_candidates 一致：r['倍率']=市场价÷代发价）。
        # 铁律边界不允许任何路径绕行——即便 rows 已在池级过滤过，追加前仍复跑一遍，
        # 越界款不进补位池并留痕 l7_extra_ratio_drop。
        _plo = num(rules['price'].get('item_ratio_min'))
        _phi = num(rules['price'].get('item_ratio_max'))
        if _plo is None:
            _plo = num((rules.get('selection') or {}).get('item_ratio_min'))
        if _phi is None:
            _phi = num((rules.get('selection') or {}).get('item_ratio_max'))
        extra = []
        _n_ratio_drop = 0
        for r in rows:
            if r['_pid'] in cids or num(r.get(field)) is None or num(r[field]) >= cur_min:
                continue
            _rt = r['倍率'] or 0
            if (_plo is not None and _rt < _plo - 1e-9) or \
               (_phi is not None and _rt > _phi + 1e-9):
                _n_ratio_drop += 1
                continue
            extra.append(r)
        if not extra:
            return cands
        extra.sort(key=lambda x: (int(x.get('_mark_level', 1) or 0),
                                  catalog_order_rank(x), -(x['倍率'] or 0)))
        for r in extra:
            r['_pref'] = hit(r) or bool(r.get('_pref'))
        mark_stat['l7_extra'] = len(extra)
        mark_stat['l7_extra_min'] = min(num(r[field]) for r in extra)
        if _n_ratio_drop:
            mark_stat['l7_extra_ratio_drop'] = _n_ratio_drop
        return cands + extra

    info = []
    if strict and groups and rows:
        thr_default = num((rules.get('seasonal') or {}).get('min_share'))
        thr_default = 0.5 if thr_default is None else float(thr_default)
        enforce, skipped = [], []
        for g in groups:
            inside = [r for r in rows if group_hit(r, g)]
            if not inside:
                continue          # 该品类没出现在这个槽位 → 完全不干预
            thr = num(g.get('min_share'))
            thr = thr_default if thr is None else float(thr)
            share = len(inside) / max(len(rows), 1)
            if share + 1e-9 >= thr:
                enforce.append(g)
            else:
                skipped.append({'group': g.get('name', ''), 'share': round(share, 3),
                                'threshold': thr, 'inside': len(inside),
                                'applied': 'skip', 'label': '未触发（该槽位品类占比不足）'})
        if enforce:
            kept, ninfo = seasonal_narrow(rows, enforce)
            info = ninfo + skipped
            if len(kept) < len(rows):
                return l7_budget_fill(take(kept)), take(rows_all), info, mark_stat
        else:
            info = skipped
    return l7_budget_fill(take(rows)), (take(rows_all) if mark_stat['narrowed']
                                        else None), info, mark_stat


def merge_season_info(acc, item):
    """同一组在多个槽位都命中时合并计数；best 取最小、fallback 取「或」，
    applied 取更强的一档（strict > skip），share 取最大，统一交付与质检口径"""
    for e in acc:
        if e['group'] == item.get('group'):
            prev_best = e.get('best', 99)
            inc_best = item.get('best', 99)
            for k, v in (item.get('counts') or {}).items():
                e['counts'][k] = e['counts'].get(k, 0) + v
            e['best'] = min(prev_best, inc_best)
            # 标签要跟着最优层走：A 槽位池里没有首选层（best=1，label=「其他品牌或标品」）
            # 而 B 槽位池里有（best=0，label=「周黑鸭 常温款」）时，合并后必须用后者的标签，
            # 否则说明页会印出「首选层 4 款」又「该品类无首选项」这种自相矛盾的句子。
            if inc_best < prev_best and item.get('label'):
                e['label'] = item['label']
            e['fallback'] = bool(e.get('fallback')) or bool(item.get('fallback'))
            e['no_tier0'] = e['best'] > 0
            e['inside'] = e.get('inside', 0) + item.get('inside', 0)
            e['share'] = max(float(e.get('share') or 0), float(item.get('share') or 0))
            if item.get('applied') == 'strict':
                e['applied'] = 'strict'
            if item.get('note'):
                e['note'] = item['note']
            if item.get('label') and not e.get('label'):
                e['label'] = item['label']
            # 同一组在别的槽位被跳过、在本槽位真正触发时，skipped 的「未触发」标签
            # 会和 applied=strict 自相矛盾（说明页会打印「品类已出现→首选=未触发」），
            # 以 strict 那次的标签为准。
            if (item.get('applied') == 'strict' and item.get('label')
                    and str(e.get('label') or '').startswith('未触发')):
                e['label'] = item['label']
            return acc
    acc.append({**item, 'counts': dict(item.get('counts') or {})})
    return acc


def slot_units(cands, count, field, total_cap, unit_cap=6000, total_min=0.0):
    """ count 件内部组合。2026-12-02：增加 total_min 下界并改带剪枝枚举——
    原来先把全部组合按总价升序排再截前 6000，目标价带（如 400-450）会被
    最便宜的 6000 组挤掉，导致回退到知名品牌后仍报「凑不出预算」。"""
    if count <= 0:
        return [[]]
    arr = sorted(cands, key=lambda r: r[field])
    lo, hi = float(total_min or 0), float(total_cap or 1e18)
    if count == 1:
        return [[x] for x in arr if lo - 1e-9 <= x[field] <= hi + 1e-9]
    n = len(arr)
    suffix = [0.0] * (n + 1)
    for i in range(n - 1, -1, -1):
        suffix[i] = suffix[i + 1] + arr[i][field]
    out = []

    def rec(start, chosen, s):
        if len(out) >= unit_cap:
            return
        need = count - len(chosen)
        if need == 0:
            if s + 1e-9 >= lo:
                out.append(list(chosen))
            return
        if start + need > n or s + suffix[start] < lo - 1e-9:
            return
        for i in range(start, n - need + 1):
            ns = s + arr[i][field]
            if ns > hi + 1e-9:
                break
            if ns + suffix[i + 1] < lo - 1e-9:
                continue
            chosen.append(arr[i])
            rec(i + 1, chosen, ns)
            chosen.pop()
            if len(out) >= unit_cap:
                return

    rec(0, [], 0.0)
    return out


def score_set(items, rules, hot=None, hot_bonus=HOT_PAIR_BONUS, hot_cap=HOT_PAIR_CAP):
    """打分。热门搭配（hot_pairs）命中按每条加分、总额封顶，避免一组方案被搭配项独霸。"""
    p, o = rules['price'], rules['other']
    s = sum(x[p['field']] for x in items)
    m = sum(x['市场价'] for x in items)
    ratio = m / s if s else 0
    tier = sum(TIER_PTS.get(x['_tier'], 0.3) for x in items) / len(items)
    target = (p['sum_min'] + p['sum_max']) / 2 if p['sum_max'] < 1e8 else s
    near = 1 - min(abs(s - target) / max(target * 0.15, 1), 1)
    # 2026-12-06 用户追加：预算「越接近档位上限越有性价比」。原 near 以区间中点为
    # 目标，天然把组合压在 75%~90% 档位；这里允许用单调的预算利用率替换该偏好，
    # 总权重不变（仍是 0.15 的预算项），不会把倍率/定制/品牌权重挤掉。
    # 默认 None = 完全保持旧口径；只有 rules.other.budget_util_weight 显式配置才生效。
    _buw = num(o.get('budget_util_weight'))
    util = 0.0
    if _buw is not None and p['sum_max'] < 1e8:
        util = min(s / float(p['sum_max']), 1.0)
        near_w, util_w = 0.0, max(0.0, float(_buw))
    else:
        near_w, util_w = 0.15, 0.0
    pri = sum(1 for x in items if x['品牌'] in o['priority_brands']) / len(items)
    if o.get('rank_by_brand_tier'):
        # 用户 2026-12-04：不按倍率排，品牌等级主导（倍率仅留 0.05 作微弱打破平手）
        base = (0.05 * min(ratio / o['ratio_cap'], 1) + 0.65 * tier
                + near_w * near + util_w * util + 0.15 * pri)
    else:
        base = (0.50 * min(ratio / o['ratio_cap'], 1) + 0.20 * tier
                + near_w * near + util_w * util + 0.15 * pri)
    if (any(sl.get('prefer') or sl.get('prefer_any') for sl in rules['category']['slots'])
            or (rules.get('seasonal') or {}).get('active')):
        base += 0.30 * sum(1 for x in items if x.get('_pref')) / len(items)
    hits = [pair_label(h) for h in (hot or []) if pair_hit(items, h)]
    if hits:
        base += min(hot_bonus * len(hits), hot_cap)
    # 【定制】【入仓】款加分（用户 2026-11-25 升为最高优先级）：候选收敛之外再给排序加权，
    # 让「同样合规」的套里标记款多的排前面——这就是用户要的「同一个档位展示更多定制产品」。
    # 权重可在 assets/selection.json 的 top_priority.mark_score_weight 调（默认 0.30）。
    if o.get('mark_prefer'):
        mw = num(o.get('mark_weight'))
        mw = 0.30 if mw is None else max(0.0, float(mw))
        n_mk = sum(1 for x in items if x.get('_mark_level') == 0)
        base += mw * n_mk / len(items)
        if n_mk == len(items):
            base += 0.05            # 整整齐齐都是定制款，再加一点点
    # 档期品牌优先（用户 2026-12-08）：12-01~02-28 套内命中指定品牌/指定产品的件占比
    # × weight 加分。软优先——只影响势均力敌时的排序，不锁死、不突破硬约束。
    dp = rules.get('date_prefer') or {}
    if dp.get('active') and dp.get('weight'):
        w_dp = max(0.0, float(dp.get('weight') or 0.12))
        base += w_dp * sum(1 for x in items if x.get('_date_pref')) / len(items)
    # 【档位候选索引软加分】2026-12-12：当前档位按 sum_max 判带，套内单品价落在该档
    # anchor/main/support 偏好价位带的件占比 × weight。只是「该价位单品适合当本档什么角色」
    # 的软提示，单品价≠档位预算（口径32），不重定义 sum_max、不进候选池/top-N、零塌套。
    ti = rules.get('tier_index') or {}
    if ti.get('active') and ti.get('weight'):
        edges = [num(e) for e in (ti.get('price_band_edges') or [150, 200, 300, 400, 500, 800])]
        edges = [float(e) for e in edges if e is not None]
        te = [num(e) for e in (ti.get('tier_band_by_sum_max') or [150, 200, 300, 400, 500, 800, 1e9])]
        te = [float(e) for e in te if e is not None]
        tk = _tier_key(p.get('sum_max'), te)
        pref = ((ti.get('tiers') or {}).get(tk) or {}) if tk else {}
        wanted = set()
        for role in ('anchor', 'main', 'support'):
            for b in (pref.get(role) or []):
                try:
                    wanted.add(int(b))
                except (TypeError, ValueError):
                    pass
        if wanted:
            w_ti = max(0.0, float(ti.get('weight') or 0.0))
            n_hit = sum(1 for x in items if _price_band(x.get(p['field']), edges) in wanted)
            base += w_ti * n_hit / len(items)
    # 【品类代表品牌软加分】2026-12-12：套内「产品分类命中映射且品牌命中代表列表」的件占比
    # × weight，与 hot_pairs/date_prefer 同构。只影响排序，不硬锁品牌、不突破任何硬约束。
    cbm = rules.get('category_brand_map') or {}
    if cbm.get('active') and cbm.get('weight'):
        cmap = cbm.get('map') or {}
        w_cb = max(0.0, float(cbm.get('weight') or 0.10))
        n_hit = 0
        for x in items:
            cat = str(x.get('产品分类') or '').strip()
            spec = cmap.get(cat)
            if not spec:
                continue
            rep = {norm_key(b) for b in (spec.get('brands') or []) if str(b).strip()}
            if rep and (brand_parts(x.get('品牌')) & rep):
                n_hit += 1
        base += w_cb * n_hit / len(items)
    # 【结构配比软加分】固定口径 67（2026-12-15）：按每件【代发价】占本套 Σ代发价 的份额，与模板
    # 向量（降序）算贴合度 1 - 0.5×Σ|实际-目标|，× weight 加分。软参考——只影响同合规方案的
    # 排序，不剪枝、不卡硬约束；并重型各件平权、不指定主品；件数不符的套不参与（不加不减）。
    pt = rules.get('proportion_template') or {}
    if pt.get('active') and num(pt.get('weight')):
        _pvals = [num(x.get('代发价')) for x in items]
        if all(v is not None for v in _pvals):
            _pfit = proportion_fit(_pvals, pt.get('shares') or [])
            if _pfit is not None:
                base += max(0.0, float(pt.get('weight') or 0.0)) * _pfit
    return base, ratio, hits


def build_slots(base, rules, groups, strict, base_all=None):
    """按槽位生成内部组合。

    收敛顺序（先进先出，越靠前越硬）：【定制】【入仓】优先 → 春节首选层 → top-N 截断。
    收敛后凑不出组合就回退全量候选并留痕（回退也要在说明页写明，不许静默降级）。
    """
    p, c = rules['price'], rules['category']
    field = p['field']
    lbl = str(rules['other'].get('mark_label') or '标记产品')
    tier_labels = [str(t.get('label') or '第%d档' % (i + 1))
                   for i, t in enumerate(rules['other'].get('mark_tiers') or [])]
    slots, season_info = [], []
    mark_sum = {'enabled': bool(rules['other'].get('mark_prefer')), 'slots': 0,
                'narrowed': 0, 'fallback': 0, 'pool': 0, 'marked': 0, 'mid': 0,
                'tier_count': len(tier_labels),
                'narrowed_l0': 0, 'narrowed_l1': 0, 'narrowed_l2': 0, 'narrowed_l3': 0,
                'brand_relaxed': [], 'layers': []}
    for slot in c['slots']:
        cands, full, info, mark_stat = slot_candidates(base, slot, rules, groups, strict)
        if not cands and base_all is not None:
            # 白名单把这个槽位清空了（如海水产品/食用菌/巧克力 价册里只有白牌）：
            # 退回全品牌候选并留痕，别把整个任务打成 0 套；说明页与 QC 都会点名。
            cands, full, info, mark_stat = slot_candidates(base_all, slot, rules, groups, strict)
            if cands:
                mark_sum['brand_relaxed'].append(slot['name'])
                print('  [warn] 槽位「%s」在可识别品牌白名单内无货，已放宽到全品牌候选（%d 款，'
                      '说明页会披露）' % (slot['name'], len(cands)))
        if not cands:
            raise SystemExit(f'槽位「{slot["name"]}」无候选，请放宽 match / brand_tier / max_price')
        lo = int(slot.get('count', 1))
        hi = max(lo, int(slot.get('count_max', lo)))

        # 单槽位场景：内部组合的合计就是整套合计，直接按场景预算下界剪枝；
        # 多槽位场景各槽只出一部分件数，下界交给后续 solve 判定，这里传 0。
        tmin = float(p['sum_min']) if len(c['slots']) == 1 else 0.0

        def units_of(rows):
            u = []
            for k in range(lo, hi + 1):
                u += [(k, x) for x in slot_units(rows, k, field, p['sum_max'],
                                                 total_min=tmin)]
            return u

        note = ''
        units = units_of(cands)
        n_strict = sum(1 for i in info if i.get('applied') == 'strict')
        skips = [i for i in info if i.get('applied') == 'skip']
        reasons = []
        if mark_stat.get('narrowed'):
            lv = int(mark_stat.get('narrowed_level') or 0)
            kept_n = sum(int(n) for k, n in (mark_stat.get('level_counts') or {}).items()
                         if int(k) <= lv)
            labels = tier_labels[:lv + 1] or [lbl]
            reasons.append('%s逐档补齐 %d/%d（双标签 %d 件）'
                           % (' → '.join(labels), kept_n, mark_stat['pool'],
                              mark_stat['marked']))
        if n_strict:
            reasons.append('春节首选层')
        # 2026-12-02：用户明确「双标签优先，组不了再考虑知名品牌」。原来只在
        # units 完全为空时回退；双标签款本身能互组、但价格上限够不到场景预算时
        # 也要回退，否则会把 400-450 的档位整档丢掉。
        u_max = max((sum(x[field] for x in u[1]) for u in units), default=0.0) if units else 0.0
        reach = bool(units) and u_max + 1e-9 >= float(p['sum_min'])
        if full is not None and not reach:
            note = ('%s 凑不出预算内组合，本槽位回退全量候选' % '＋'.join(reasons)
                    if reasons else '候选凑不出预算内组合，本槽位回退全量候选')
            units = units_of(full)
            if units:
                cands = full
                mark_stat['narrowed'] = False
                mark_stat['fallback'] = True
                for i in info:
                    merge_season_info(season_info, ({**i, 'fallback': True, 'note': note}
                                                    if i.get('applied') == 'strict' else i))
        else:
            if reasons:
                note = '已收敛：' + '＋'.join(reasons)
            for i in info:
                merge_season_info(season_info, i)
        if not units:
            raise SystemExit(f'槽位「{slot["name"]}」凑不出件数组合（count={lo}~{hi}），'
                             f'请放宽 max_price / count，或提高 price.sum_max')
        mark_sum['slots'] += 1
        mark_sum['narrowed'] += 1 if mark_stat.get('narrowed') else 0
        mark_sum['fallback'] += 1 if mark_stat.get('fallback') else 0
        mark_sum['pool'] += int(mark_stat.get('pool') or 0)
        mark_sum['marked'] += int(mark_stat.get('marked') or 0)
        mark_sum['mid'] += int(mark_stat.get('mid') or 0)
        lv = mark_stat.get('narrowed_level')
        if lv is not None and 0 <= int(lv) <= 3:
            mark_sum['narrowed_l%d' % int(lv)] += 1
        mark_sum['layers'].append({
            'slot': slot['name'], 'pool': int(mark_stat.get('pool') or 0),
            'marked': int(mark_stat.get('marked') or 0), 'known': int(mark_stat.get('mid') or 0),
            'level_counts': mark_stat.get('level_counts') or {},
            'narrowed_level': lv,
            'layer': ('其他合适搭配（预算回退）' if mark_stat.get('fallback')
                      else (' → '.join(tier_labels[:int(lv) + 1])
                            if lv is not None else '未收敛')),
            'fallback': bool(mark_stat.get('fallback'))})
        slots.append({'name': slot['name'], 'units': units,
                      # 固定口径 62②：槽位角色 main/sub/other，三层唯一性用
                      'role': str(slot.get('role') or '').lower(),
                      # L7 trace 用：该槽位最终候选款数（收敛/放宽后口径）
                      'n_cands': len(cands),
                      'l7_relaxed': bool(mark_stat.get('l7_relaxed')),
                      'enforced': {i['group'] for i in info if i.get('applied') == 'strict'},
                      'mark_narrowed': bool(mark_stat.get('narrowed')),
                      # 该槽位候选池内每组的最优层（≠ 全局最优：池里没有首选层款时它会是 1）
                      'best': {i['group']: i.get('best') for i in info
                               if i.get('applied') == 'strict'}})
        skip_txt = ('；品类未出现/占比不足不触发：' +
                    '、'.join(f"{i['group']} {i.get('share', 0):.0%}" for i in skips)) if skips else ''
        print(f'  槽位「{slot["name"]}」候选 {len(cands)} 款'
              f'{"（" + note + "）" if note else ""}{skip_txt} → 内部组合 {len(units)}')
    return slots, season_info, mark_sum


# ---------------- 场景（scenario）与热门搭配 ----------------
def pair_label(pair):
    if pair.get('label'):
        return str(pair['label'])
    return '%s + %s' % ('/'.join(str(x) for x in (pair.get('a') or [])),
                        '/'.join(str(x) for x in (pair.get('b') or [])))


def pair_hit(items, pair):
    """热门搭配是否命中：a 组、b 组各至少有一款同时出现在这套方案里。"""
    a, b = pair.get('a') or [], pair.get('b') or []
    if not a or not b:
        return False
    return any(match_all(x, a) for x in items) and any(match_all(x, b) for x in items)


def scenario_blocks(rules):
    """把场景配置展开成执行块（每块 = 一套槽位结构 + 自己的预算/配额）。

    两种用法：
      * `category.scenarios` 写多块 → **单场景多方案**：每块服务一个使用场景
        （早餐 / 年货待客 / 走亲访友…），各自独立枚举、独立配额；
      * 只写一块、或干脆不写（沿用 `category.slots`）→ **多场景通用套**：
        一套里跨几个场景，靠热门搭配把结构撑起来。

    每块可局部覆盖 `price`（各场景预算不同，如早餐档 60、年货档 150）、`other`、
    `exclude`、`max_sets`、`hot_pairs`，不必拆成多个 rules 文件。
    """
    c = rules['category']
    raw = c.get('scenarios') or []
    pair_cfg = rules.get('pairing') or {}
    hot_default = list(pair_cfg.get('hot_pairs') or []) if pair_cfg.get('enabled', True) else []
    bonus = num(pair_cfg.get('bonus'))
    bonus = HOT_PAIR_BONUS if bonus is None else float(bonus)
    cap = num(pair_cfg.get('cap'))
    cap = HOT_PAIR_CAP if cap is None else float(cap)

    def block(src, i):
        return {
            'name': str(src.get('name') or c.get('scene_name')
                        or ('场景%d' % i if raw else '综合')),
            'scene': str(src.get('scene') or c.get('scene') or ''),
            'desc': str(src.get('desc') or c.get('scene_desc') or ''),
            'tier': src.get('tier'),
            'slots': (src.get('slots') or []) if raw else list(c['slots']),
            'price': dict(src.get('price') or {}),
            'other': dict(src.get('other') or {}),
            'exclude': list(src.get('exclude') or []),
            # 场景簇（用户 2026-11-24）：该场景允许出现的品类簇。不写就按场景名自动判定
            'clusters': (src.get('clusters') if src.get('clusters') is not None
                         else (None if raw else c.get('clusters'))),
            'max_sets': src.get('max_sets'),
            'hot': list(src['hot_pairs']) if 'hot_pairs' in src else hot_default,
            'hot_bonus': bonus, 'hot_cap': cap,
            'explicit': bool(raw),      # 是否真的配了场景（否则只是兼容旧配置的单块）
        }

    blocks = [block(s, i) for i, s in enumerate(raw, 1)] if raw else [block({}, 1)]
    for b in blocks:
        if not b['slots']:
            raise SystemExit('场景「%s」没有槽位：category.scenarios[].slots 不能为空' % b['name'])
    return blocks


def block_rules(rules, block):
    """把场景覆盖叠加到全局规则上（浅拷贝，不污染 rules）"""
    p = dict(rules['price'])
    p.update({k: v for k, v in block['price'].items() if v is not None})
    o = dict(rules['other'])
    o.update({k: v for k, v in block['other'].items() if v is not None})
    c = dict(rules['category'])
    c['slots'] = block['slots']
    c['exclude'] = list(rules['category'].get('exclude') or []) + block['exclude']
    # 2026-12-09 固定口径 32：档位市场价硬门槛——派生只在这里做一次，evaluate 只判不算。
    # p 已含 rules 全局键 + 场景覆盖键；hand_min 是手填 market_sum_min，派生取 max（只加严）。
    ratio = num(p.get('market_sum_tier_ratio')) or 0
    smax = num(p.get('sum_max')) or 0
    inf_max = num(o.get('mst_infinite_budget_max'))
    inf_max = float(inf_max) if inf_max is not None else 1e8
    fixed_exempt = bool(o.get('mst_fixed_exempt'))
    if (ratio and ratio > 0 and smax < inf_max
            and not (block.get('fixed') and fixed_exempt)):
        hand_min = num(p.get('market_sum_min')) or 0
        floor = round(smax * float(ratio), 2)
        p['market_sum_min'] = max(hand_min, floor)
        p['_market_sum_tier'] = {'enabled': True, 'tier_price': smax,
                                 'ratio': float(ratio), 'floor': floor,
                                 'hand_min': hand_min,
                                 'effective': round(p['market_sum_min'], 2)}
    else:
        p['_market_sum_tier'] = {'enabled': False,
                                 'reason': '无限预算或ratio关闭或固定套豁免'}
    return {'price': p, 'other': o, 'category': c,
            'seasonal': rules.get('seasonal') or {}, 'name': rules.get('name'),
            # 低倍率兜底是全局口径，场景块要能读到（用户 2026-11-23）
            'low_ratio': rules.get('low_ratio') or {},
            # 透传三项软加分（守门人2026-12-12修复：score_set读的是sub，缺此三项导致口径29等长期未生效）
            'date_prefer': rules.get('date_prefer') or {},
            'tier_index': rules.get('tier_index') or {},
            'category_brand_map': rules.get('category_brand_map') or {},
            # 2026-12-12 品类品牌索引：score_set/take 读的是 sub，缺此键则 CLI 正式路径静默失效
            'brand_index': rules.get('brand_index') or {},
            # 2026-12-15 固定口径 67：结构配比软参考（score_set 读 sub，缺此键同样静默失效）
            'proportion_template': rules.get('proportion_template') or {}}


# ---------------- 场景簇（一个方案 = 一个场景，用户 2026-11-24，优先级最高） ----------------
# 米面粮油属于「厨房刚需」簇，坚果/糕点/肉休食/饮料属于「休闲待客」簇：
# 一套方案里混两个场景的货，等于把米面油和零食礼盒塞进同一个礼箱，卖给谁都不对。
# 判定表在 assets/scene.clusters.json（按性质族归簇），脚本只读不改。
# 三种模式：
#   subset  = 一套里的簇必须都在该场景声明/判定出的簇列表内（多簇=场景本身就要跨簇，必须披露）
#   single  = 场景没声明簇时的默认：同一套里只能出现一个簇（宁缺勿混）
#   off     = 不做簇约束（只有用户明确要求才用）
def resolve_cluster_gate(rules, block):
    """算出某个场景块的簇闸门（mode / 允许的簇 / 判定来源）。"""
    conf = rules.get('scene_cluster') or {}
    name = block.get('name') or ''
    if not conf.get('enabled', True):
        return {'mode': 'off', 'allowed': [],
                'source': '本次关闭（category.unique_scene=false 或 --no-scene-cluster）',
                'label': '', 'why': ''}
    raw = block.get('clusters')
    if isinstance(raw, str):
        raw = [raw]
    if raw:
        keys = [str(x).strip() for x in raw if str(x).strip()]
        if any(k in ('*', 'all', 'any', '全部') for k in keys):
            return {'mode': 'off', 'allowed': [],
                    'source': '场景显式声明 clusters: *（豁免，交付表会注明）',
                    'label': '', 'why': ''}
        valid = set(scene_cluster.keys())
        bad = [k for k in keys if k not in valid]
        keys = [k for k in keys if k in valid]
        if bad:
            print('  [warn] 场景「%s」clusters 里有未知簇 %s，已忽略；可选：%s'
                  % (name, bad, '、'.join(sorted(valid))))
        if keys:
            return {'mode': 'subset', 'allowed': keys,
                    'source': '场景显式声明 clusters', 'label': '', 'why': ''}
    ks, label, hit, why = scene_cluster.scene_clusters(
        block.get('name'), block.get('scene'), block.get('desc'))
    if ks:
        return {'mode': 'subset', 'allowed': list(ks),
                'source': '场景关键词「%s」自动判定（%s）' % (hit, label),
                'label': label, 'why': why}
    mode = str(conf.get('default_mode') or 'single')
    if mode not in ('single', 'off'):
        mode = 'single'
    return {'mode': mode, 'allowed': [],
            'source': '未声明场景簇 → 默认「一套只能同簇」', 'label': '', 'why': ''}


def gate_txt(gate):
    """一行文字描述闸门，命令行与交付表共用同一口径。"""
    if not gate or gate['mode'] == 'off':
        return '不做簇约束（%s）' % (gate or {}).get('source', '')
    if gate['mode'] == 'single':
        return '同一套只能同簇（%s）' % gate['source']
    return '允许 %s（%s）' % ('＋'.join(scene_cluster.label_of(k) for k in gate['allowed']),
                             gate['source'])


# ---------------- 春节固定套（seasonal.fixed_sets） ----------------
# 用户 2026-11-22 明确要求：春节方案里必须各有 1 套 周黑鸭常温款 / 特诺娜 / 纽仕兰 3.6g 纯牛奶。
# 与「春节限定优先」的区别：限定优先是**在槽位里挑首选品牌**，不保证出套；固定套是**独立成场景、
# 锚点必须出现**，等于给这三条各留一个坑位，别被主场景的去重和配额吃掉。
FIXED_THEME_KEYS = ('春节', '新春', '年货', '年礼', '过年', '年味', '拜年', '年货节')


def theme_text(rules):
    """把任务的「主题文字」拼起来，用于判断这是不是春节/年货任务。
    只看 rules 里写的场景与名称，不看价册产品名（否则「春节限定款」会把所有任务都点亮）。"""
    c = rules.get('category') or {}
    parts = [rules.get('name') or '', c.get('scene') or '',
             c.get('scene_name') or '', c.get('scene_desc') or '']
    for s in c.get('scenarios') or []:
        parts += [str(s.get('name') or ''), str(s.get('scene') or ''), str(s.get('desc') or '')]
    return ' '.join(parts)


def fixed_sets_wanted(rules):
    """返回 (是否启用固定套, 原因)。fixed_sets_enabled: true / false / auto（默认）。"""
    sea = rules.get('seasonal') or {}
    if not sea.get('active'):
        return False, '春节限定未生效（%s）' % (sea.get('reason') or '不在活动期')
    if not sea.get('fixed_sets'):
        return False, '配置里没有 fixed_sets'
    flag = sea.get('fixed_sets_enabled', 'auto')
    if flag is True or str(flag).lower() in ('true', 'always', 'on', '1', 'yes'):
        return True, '按配置/参数强制启用'
    if flag is False or str(flag).lower() in ('false', 'off', 'none', '0', 'no'):
        return False, '按配置/参数关闭'
    hit = [k for k in FIXED_THEME_KEYS if k in theme_text(rules)]
    if hit:
        return True, '任务主题含「%s」' % '、'.join(hit)
    return False, '任务不是春节/年货主题（未含 %s），不追加固定套' % '/'.join(FIXED_THEME_KEYS)


def fixed_precheck(base, slots, p, rules):
    """固定套开跑前先算一遍：哪个槽位 0 款、最低价是否已超预算。
    目的是把「价册缺货」与「预算写错」分开报，而不是让 DFS 静默出 0 套。"""
    field = p['field']
    lo = hi = 0.0
    for slot in slots:
        rows = slot_rows(base, slot, field, rules)
        need = int(slot.get('count', 1))
        prices = [num(r.get(field)) for r in rows]
        prices = sorted(x for x in prices if x is not None)
        if not prices:
            return False, 'slot_empty', '槽位「%s」在价册里没有候选（条件：%s）' % (
                slot.get('name'), '、'.join(slot.get('match') or slot.get('any') or []))
        if len(prices) < need:
            return False, 'slot_empty', '槽位「%s」只有 %d 款，凑不出 %d 件' % (
                slot.get('name'), len(prices), need)
        lo += sum(prices[:need])
        hi += sum(prices[-need:])
    if lo > p['sum_max'] + 1e-6:
        return False, 'budget', '最低可凑 %s 已超预算上限 %s' % (round(lo, 1), p['sum_max'])
    if hi < p['sum_min'] - 1e-6:
        return False, 'budget', '最高可凑 %s 仍低于预算下限 %s' % (round(hi, 1), p['sum_min'])
    return True, '', ''


def fixed_count_feasible(base, slots, p, rules):
    """2026-12-12 实测驱动口径：静态只判「确定无解」，不做达标判定（守门裁定口径10）。

    入参约束（补强B）：
      * base 必须「与 solve_block 同源」——已过 blk.exclude 与场景簇 gate 过滤的候选池，
        不能用未过滤的全量 base，否则 lo/hi 会把簇外/排除品算进来，判定失真。
      * p 必须是 block_rules() L2150-2165 派生后的 p（含 _market_sum_tier），
        floor 直接取派生结果，不在本函数另算一套未派生值。

    只在下列「确定无解」情况返回 impossible=True（直接 skip，不进实测、不扩件）：
      (a) 某槽在同源池里凑不出 need 件（slot_empty）；
      (b) 代发 lo > sum_max（装不下——扩件只会更装不下，故不扩件）；
      (c) 代发 hi < sum_min（够不到下限——扩件只增上界仍够不到，故不扩件）；
      (d) 派生市场价上界 mkt_hi < floor（连最贵组合都过不了门槛）。
    严禁再用「lo≤sum_max 或 mkt_hi≥floor」反推「达标/能出套」——上界达标≠能出套：
    性质族去重/品牌唯一/倍率仍可能把实测打到 0 套，那是 solve_block 实测的事。
    市场价一律取候选行「市场价」字段，绝不用代发价冒充。
    返回 (impossible, detail)：impossible=True 表示确定无解；detail 含 lo/hi/mkt_hi/floor
    与三个判断值供逐档审计打印与 skip 披露。
    """
    field = p['field']
    lo = hi = mkt_hi = 0.0
    for slot in slots:
        rows = slot_rows(base, slot, field, rules)
        need = max(1, int(slot.get('count', 1)))
        dps = sorted(x for x in (num(r.get(field)) for r in rows) if x is not None)
        mps = sorted(x for x in (num(r.get('市场价')) for r in rows) if x is not None)
        if len(dps) < need or len(mps) < need:
            return True, {'kind': 'slot_empty', 'slot': str(slot.get('name') or ''),
                          'lo': round(lo, 2), 'hi': round(hi, 2),
                          'mkt_hi': round(mkt_hi, 2), 'floor': None,
                          'over_budget': False, 'under_min': False, 'under_market': False,
                          'tier_enabled': False, 'impossible': True}
        lo += sum(dps[:need])
        hi += sum(dps[-need:])
        mkt_hi += sum(mps[-need:])
    smax = num(p.get('sum_max')) or 0
    smin = num(p.get('sum_min')) or 0
    _mst = p.get('_market_sum_tier') or {}
    tier_enabled = bool(_mst.get('enabled'))
    floor = _mst.get('floor') if tier_enabled else None
    over_budget = lo > smax + 1e-6
    under_min = hi < smin - 1e-6
    under_market = bool(tier_enabled and floor is not None and mkt_hi + 1e-6 < float(floor))
    impossible = bool(over_budget or under_min or under_market)
    kind = ('over_budget' if over_budget else
            'under_min' if under_min else 'market' if under_market else '')
    detail = {'kind': kind, 'impossible': impossible,
              'lo': round(lo, 2), 'hi': round(hi, 2), 'mkt_hi': round(mkt_hi, 2),
              'floor': floor, 'tier_enabled': tier_enabled,
              'over_budget': over_budget, 'under_min': under_min,
              'under_market': under_market, 'sum_min': smin, 'sum_max': smax}
    return impossible, detail


def tier_follow_scenarios(rules):
    """固定套预算跟随档位（2026-12-09 用户拍板）：取 rules.category.scenarios 里
    有 tier 且带自己 price 区间的场景作为跟随目标——每个这样的档位各展开一组固定套。
    返回空表 = 无可跟随档位，整体回退旧机制（json 写死价 + 独立「固定套」档）并披露。
    V7 追加（2026-12-09 主理人拍板，按字面落）：随预算一并继承源场景的
    price.market_sum_min（手填档位市场价门槛）与场景声明的独家槽
    （slots 里 name/match/any 任一含「独家」的槽，match 按字面 `备注 含 独家`，
    含双标签款）；源场景未声明这两个键的档位（如 500 档）不受影响。"""
    out = []
    for s in (rules.get('category', {}).get('scenarios') or []):
        t = s.get('tier')
        pr = s.get('price') or {}
        if t and pr.get('sum_min') is not None and pr.get('sum_max') is not None:
            excl = []
            for sl in (s.get('slots') or []):
                txt = ' '.join([str(sl.get('name') or '')]
                               + [str(c) for c in (sl.get('match') or [])]
                               + [str(c) for c in (sl.get('any') or [])])
                if '独家' in txt:
                    excl.append(dict(sl))
            out.append({'tier': str(t), 'name': str(s.get('name') or t),
                        'sum_min': float(pr['sum_min']), 'sum_max': float(pr['sum_max']),
                        'market_sum_min': pr.get('market_sum_min'),
                        'exclusive_slots': excl})
    return out


def _tier_label_num(t):
    """从档位标签里解析首个整数：'300'→300、'500元档'→500、'300档'→300；解析不出→None。"""
    m = re.search(r'(\d+)', str(t or ''))
    return int(m.group(1)) if m else None


def legacy_fixed_tier(rules, fid, src, json_rng, tiers_cache=None):
    """legacy 模式（fixed_sets_price_follow=false 或无 tier 场景）下固定套并入哪张档位表。

    返回 (tier, basis)：
      1) src 条目自带 tier              → (tier, 'explicit')
      2) other.fixed_sets_sheet_map[fid]，再 '_default' → (tier, 'map')
      3) 档位标签数值距离：取 category.scenarios 里有 tier 且带 price 的场景去重 tier，
         解析标签首个整数，取 |json 价区间中点 − 标签数值| 最小者 → (tier, 'label-distance')
      4) 解析不出数值 / 没有可比值档 → ('固定套', 'unresolved')（独立档，meta 披露）
    只决定工作表归属，不动预算（预算仍按 assets json 原配置价 json_rng）。
    """
    own = src.get('tier')
    if own and str(own).strip():
        return str(own).strip(), 'explicit'
    smap = rules['other'].get('fixed_sets_sheet_map') or {}
    if isinstance(smap, dict):
        if fid in smap and str(smap[fid]).strip():
            return str(smap[fid]).strip(), 'map'
        if '_default' in smap and str(smap['_default']).strip():
            return str(smap['_default']).strip(), 'map'
    tiers = tiers_cache if tiers_cache is not None else [t['tier'] for t in tier_follow_scenarios(rules)]
    # 去重保序
    seen, uniq = set(), []
    for t in tiers:
        if t not in seen:
            seen.add(t)
            uniq.append(t)
    mid = (num(json_rng[0]) + num(json_rng[1])) / 2.0 if len(json_rng) == 2 and \
        num(json_rng[0]) is not None and num(json_rng[1]) is not None else None
    best, best_d = None, None
    if mid is not None:
        for t in uniq:
            n = _tier_label_num(t)
            if n is None:
                continue
            d = abs(mid - n)
            if best_d is None or d < best_d:
                best, best_d = t, d
    if best is not None:
        return str(best), 'label-distance'
    return '固定套', 'unresolved'


def fixed_blocks(rules, base, entries=None, group='chunjie'):
    """把固定套配置展开成可执行的场景块（排在主场景之前，先占配额/品名坑）。

    entries 为空时取 seasonal.fixed_sets（春节固定套）；常驻固定套（上海品牌套）
    从 assets/fixed.sets.json 传入 entries 并标 group='always'。
    返回 (blocks, skipped)。skipped 里的每一条都要在交付表披露，不允许静默消失。

    固定套预算跟随档位（2026-12-09 用户拍板，other.fixed_sets_price_follow 默认开）：
    每个「有 tier 且有自己的 price 区间」的场景档位各展开一组固定套——
    block.price = 该档位 sum_min/sum_max（覆盖 assets json 写死价）、block.tier = 档位 tier
    （渲染自然并入对应档位工作表）、block.price_follow 携带披露信息（原 json 价区间 +
    跟随到哪个档）。锚点品牌硬要求、Σ市场价门槛不豁免（block_rules 按档位 sum_max 派生）、
    显式跨簇声明全部不变；某档位凑不出走既有 fixed_precheck 跳过披露路径，不用 json 旧价兜底。
    当前 rules 没有任何有 tier 的场景时整体回退旧机制，meta.fixed_price_follow 披露。
    """
    sea = rules.get('seasonal') or {}
    src_list = list(entries) if entries is not None else list(sea.get('fixed_sets') or [])
    pair_cfg = rules.get('pairing') or {}
    hot_default = list(pair_cfg.get('hot_pairs') or []) if pair_cfg.get('enabled', True) else []
    bonus = num(pair_cfg.get('bonus'))
    bonus = HOT_PAIR_BONUS if bonus is None else float(bonus)
    cap = num(pair_cfg.get('cap'))
    cap = HOT_PAIR_CAP if cap is None else float(cap)
    out, skipped = [], []
    follow_on = bool(rules['other'].get('fixed_sets_price_follow', True))
    tier_scens = tier_follow_scenarios(rules) if follow_on else []
    follow_mode = bool(tier_scens)
    merge_tier = bool(rules['other'].get('fixed_sets_merge_tier', True))
    _legacy_tiers = [t['tier'] for t in tier_follow_scenarios(rules)]  # legacy 派生档位用（不受 follow 开关影响）
    for i, src in enumerate(src_list, 1):
        fid = str(src.get('id') or ('S%02d' if group == 'always' else 'F%02d') % i)
        name = str(src.get('name') or ('固定套%d' % i))
        # 原 assets json 写死价区间（仅 S01/B 组仍写）；F01-F03 已删 price，
        # 披露里不再出现「原配置价 X~Y」，避免被误读成独立预算。
        json_price = {k: v for k, v in (src.get('price') or {}).items() if v is not None}
        json_p = dict(rules['price'])
        json_p.update(json_price)
        json_rng = [json_p['sum_min'], json_p['sum_max']]
        json_rng_disp = ([json_price['sum_min'], json_price['sum_max']]
                         if json_price.get('sum_min') is not None
                         and json_price.get('sum_max') is not None else [])
        inherit_global = not bool(json_rng_disp)
        anc = src.get('anchor') or {}
        amatch = list(anc.get('match') or [])
        aany = list(anc.get('any') or [])
        variants = tier_scens if follow_mode else [None]
        for var in variants:
            if var is None:
                # legacy 机制：预算按 assets json 原配置价（不跟随档位）。
                # 2026-12-10 优化1：并入哪张档位表与预算是否跟随解耦——merge_tier=true 时
                # 按「条目 tier / sheet_map / 档位标签数值距离」派生并入对应档位工作表，
                # 但预算仍是原配置价（pf.enabled=False、pf.merge=True），不谎称跟随。
                price = dict(json_price)
                if merge_tier:
                    tier, basis = legacy_fixed_tier(rules, fid, src, json_rng,
                                                    tiers_cache=_legacy_tiers)
                    pf = {'enabled': False, 'merge': True, 'tier': tier,
                          'json_price': json_rng_disp, 'inherit_global': inherit_global,
                          'basis': basis}
                    if basis == 'unresolved':
                        pf['reason'] = '档位标签无法解析出数值，回退独立「固定套」档'
                else:
                    tier = src.get('tier') or '固定套'
                    pf = {'enabled': False, 'merge': False, 'tier': tier,
                          'json_price': json_rng_disp, 'inherit_global': inherit_global,
                          'basis': 'off'}
            else:
                # 跟随档位：预算 = 档位区间，工作表归属 = 档位 tier
                # V7 追加：一并继承源场景的 market_sum_min 与独家槽（仅当源场景声明了这些键）
                price = {'sum_min': var['sum_min'], 'sum_max': var['sum_max']}
                if var.get('market_sum_min') is not None:
                    price['market_sum_min'] = var['market_sum_min']
                tier = var['tier']
                pf = {'enabled': True, 'tier': var['tier'], 'tier_scene': var['name'],
                      'json_price': json_rng_disp, 'inherit_global': inherit_global,
                      'follow_range': [var['sum_min'], var['sum_max']]}
                if var.get('market_sum_min') is not None:
                    pf['market_sum_min_inherited'] = var['market_sum_min']
                # V7 修正（2026-12-10 主理人拍板）：条目级豁免独家槽继承——
                # S01 上海套 inherit_exclusive=false（「一套全是上海老字号」口径
                # 优先于独家要求），其余固定套默认 True 照常继承
                excl_inherit = ([dict(s) for s in (var.get('exclusive_slots') or [])]
                                if bool(src.get('inherit_exclusive', True)) else [])
                if excl_inherit:
                    pf['exclusive_slots_inherited'] = [
                        {'name': s.get('name') or '', 'count': s.get('count'),
                         'match': s.get('match') or [], 'any': s.get('any') or []}
                        for s in excl_inherit]
                elif var.get('exclusive_slots'):
                    pf['exclusive_slots_inherited'] = []
                    pf['exclusive_slots_exempt'] = True
            p = dict(rules['price'])
            p.update(price)
            rng = [p['sum_min'], p['sum_max']]
            if not (amatch or aany):
                skipped.append({'id': fid, 'name': name, 'kind': 'config', 'price_range': rng,
                                'tier': tier, 'group': group, 'price_follow': pf,
                                'reason': 'anchor.match / anchor.any 都为空，无法锁定指定款'})
                continue
            anchor_slot = {'name': str(anc.get('role') or '指定款'),
                           'match': amatch, 'any': aany, 'count': 1}
            if anc.get('exclude_any'):
                anchor_slot['exclude_any'] = list(anc['exclude_any'])
            _excl = (var.get('exclusive_slots') or []) if var else []
            if not bool(src.get('inherit_exclusive', True)):
                _excl = []
            # 2026-12-13：count=0 的槽是「按需扩配槽」，不进基础 slots，只进扩件计划。
            # 春节 F01-F03 已声明 count_mode=dynamic：基础=锚点+1 个必要配品（2 件），
            # 基础实测出套就用 2 件、0 套才按按需槽逐级扩到 3/4 件；不再默认 4 件。
            all_slot_srcs = [dict(s) for s in (src.get('slots') or [])]
            base_slot_srcs = [dict(s) for s in all_slot_srcs
                              if int(num(s.get('count', 1)) or 0) > 0]
            # 2026-12-12 实测驱动动态件数（守门裁定，取代原「价格上界达标」口径）：
            # 仅在「跟随档位分支（var is not None）+ 条目声明 count_mode=dynamic」时生效，
            # legacy 分支与未声明 count_mode 的套逐字节零回归。
            # ① 静态阶段：用「与 solve_block 同源的池 + block_rules 派生后的 p」只排除确定无解
            #    （装不下 / 够不到下限 / 市场价上界过不了门槛）；不做达标判定，绝不上界反推。
            # ② 本阶段不自行选件数：基础 slots 用各槽 count 作正式 slots，
            #    把扩展 slots（声明 expand_count 的槽换成 expand_count）挂到 blk['expand_slots']，
            #    pf 只写 count_mode + 扩件计划/原因；件数最终由主循环 solve_block 实测后回填。
            chosen_slot_srcs = base_slot_srcs
            expand_slots_for_blk = None
            if var is not None and src.get('count_mode') == 'dynamic':
                base_slots = ([anchor_slot] + [dict(s) for s in base_slot_srcs]
                              + [dict(s) for s in _excl])
                # 同源池：与 solve_block 主循环完全一致的 exclude + 场景簇 gate 过滤
                _pool = base
                if src.get('exclude'):
                    _pool = [r for r in _pool
                             if not any(match_clause(r, x) for x in src['exclude'])]
                _gate = resolve_cluster_gate(rules, {
                    'name': name, 'scene': str(src.get('scene') or ''),
                    'desc': str(src.get('desc') or ''), 'clusters': src.get('clusters')})
                if _gate['mode'] == 'subset':
                    _keep = set(_gate['allowed'])
                    _pool = [r for r in _pool
                             if not r.get('_cluster') or r['_cluster'] in _keep]
                # 派生 p（口径32）：照抄 block_rules 派生结果，不在本函数另算 floor
                _probe = {'price': price, 'other': dict(src.get('other') or {}),
                          'slots': base_slots, 'exclude': list(src.get('exclude') or []),
                          'clusters': src.get('clusters'), 'fixed': True}
                _p_derived = block_rules(rules, _probe)['price']
                # 扩件梯度（2026-12-13）：count=0 + expand_count>0 的槽是「按需扩配槽」，
                # 按配置顺序逐级加入（基础 2 件 → 3 → 4 件，能出套就停，不再默认 4 件）；
                # 旧式 count>0 且 expand_count>count 的槽（S01）保持单级扩件，零回归。
                optional_srcs = [dict(s) for s in all_slot_srcs
                                 if int(num(s.get('count', 1)) or 0) <= 0
                                 and int(num(s.get('expand_count')) or 0) > 0]
                required_srcs = [dict(s) for s in all_slot_srcs
                                 if int(num(s.get('count', 1)) or 0) > 0]
                has_expand = bool(optional_srcs) or any(
                    int(num(s.get('expand_count')) or 0) > int(num(s.get('count', 1)) or 0)
                    for s in required_srcs)
                _excl_n = sum(max(1, int(s.get('count', 1))) for s in _excl)
                n_base = 1 + sum(max(1, int(s.get('count', 1))) for s in base_slot_srcs) + _excl_n
                if optional_srcs:
                    plan_variants = []
                    for _k in range(1, len(optional_srcs) + 1):
                        _vs = [dict(s) for s in required_srcs]
                        for _o in optional_srcs[:_k]:
                            _oo = dict(_o)
                            _oo['count'] = int(num(_oo.get('expand_count')) or 0)
                            _vs.append(_oo)
                        _vslots = [anchor_slot] + _vs + [dict(s) for s in _excl]
                        plan_variants.append({
                            'slots': _vslots, 'label': '逐级+1配品（第%d级）' % _k,
                            'count': sum(max(1, int(s.get('count', 1))) for s in _vslots)})
                elif has_expand:
                    _vs = []
                    for _s in required_srcs:
                        _ss = dict(_s)
                        _ex = int(num(_ss.get('expand_count')) or 0)
                        if _ex > int(num(_ss.get('count', 1)) or 0):
                            _ss['count'] = _ex
                        _vs.append(_ss)
                    _vslots = [anchor_slot] + _vs + [dict(s) for s in _excl]
                    plan_variants = [{'slots': _vslots, 'label': '旧式单级扩件',
                                      'count': sum(max(1, int(s.get('count', 1)))
                                                   for s in _vslots)}]
                else:
                    plan_variants = []
                n_exp = max([v['count'] for v in plan_variants], default=n_base)
                # 静态只判「扩件也救不了」的确定无解才直接 skip：
                #  - slot_empty / over_budget：扩件救不了（装不下只会更装不下）；
                #  - under_min / market：基础件少、上界自然低，扩件会抬高上界，**不能**据此判死，
                #    2026-12-13 修正（原口径把 F02 500 档基础 2 件误判为无解）；交给实测→扩件。
                imp, d = fixed_count_feasible(_pool, base_slots, _p_derived, rules)
                recoverable = bool(imp and has_expand and
                                   d.get('kind') in ('under_min', 'market'))
                print('  [固定套件数] %s %s 派生floor=%s 基础%d件 lo=%s/hi=%s mkt_hi=%s → %s'
                      % (fid, tier, d.get('floor'), n_base, d.get('lo'), d.get('hi'),
                         d.get('mkt_hi'),
                         ('可扩件修正(%s)' % d.get('kind')) if recoverable else
                         (('确定无解(%s)' % d.get('kind')) if imp else '待实测')))
                if imp and not recoverable:
                    reason = ('静态确定无解：基础%d件 代发lo=%s/hi=%s vs [%s,%s]、'
                              '市场价hi=%s vs floor=%s（%s）；装不下/缺槽，不进实测、不扩件'
                              % (n_base, d.get('lo'), d.get('hi'),
                                 _p_derived.get('sum_min'), _p_derived.get('sum_max'),
                                 d.get('mkt_hi'), d.get('floor'), d.get('kind')))
                    skipped.append({'id': fid, 'name': name,
                                    'kind': d.get('kind') or 'budget', 'reason': reason,
                                    'price_range': rng, 'tier': tier, 'group': group,
                                    'price_follow': pf, 'anchor_role': anchor_slot['name'],
                                    'anchor_match': amatch or aany,
                                    'anchor_exclude': list(anc.get('exclude_any') or [])})
                    print('  [固定套] %s %s（%s）跳过：%s' % (fid, name, tier, reason))
                    continue
                # 基础 slots 作正式件数；扩件梯度挂 blk，主循环按「能出套就停」逐级实测
                chosen_slot_srcs = base_slot_srcs
                expand_slots_for_blk = [v['slots'] for v in plan_variants] if plan_variants else None
                pf['count_mode'] = 'dynamic'
                for _v in plan_variants:
                    _imp_v, _d_v = fixed_count_feasible(_pool, _v['slots'],
                                                        _p_derived, rules)
                    _v['static_impossible'] = _d_v if _imp_v else None
                pf['expand_plan'] = {
                    'from': n_base, 'to': n_exp,
                    'reason': ('基础%d件先经 solve_block 实测；实测0套才按槽位顺序逐级'
                               '扩至%d件重跑（能出套就停，无固定件数；扩件先于 L1-L5 放宽）'
                               % (n_base, n_exp)),
                    'floor': d.get('floor'), 'base_lo': d.get('lo'),
                    'base_hi': d.get('hi'), 'base_mkt_hi': d.get('mkt_hi'),
                    'variants': [{'count': v['count'], 'label': v['label'],
                                  'static_impossible': v.get('static_impossible')}
                                 for v in plan_variants],
                }
                # 旧字段保留：selfcheck/旧披露仍读 exp_static_impossible
                pf['expand_plan']['exp_static_impossible'] = (
                    plan_variants[-1].get('static_impossible') if plan_variants else None)
                if recoverable:
                    # 基础件确定够不到预算下限/市场门槛，但扩件有机会：放行到实测，
                    # 让固定预检不再提前拦掉，0 套后按 expand_slots_list 逐级重跑。
                    pf['allow_base_fail'] = True
            slots = ([anchor_slot] + [dict(s) for s in chosen_slot_srcs]
                     + [dict(s) for s in _excl])
            ok, kind, reason = fixed_precheck(base, slots, p, rules)
            # 动态件数：基础件已判定「靠扩件才够得到预算/门槛」时，不能让静态预检提前拦掉，
            # 必须先实测出 0 套再按 expand_slots 重跑（2026-12-13）。
            if not ok and pf.get('allow_base_fail'):
                ok, kind, reason = True, '', ''
            if not ok:
                skipped.append({'id': fid, 'name': name, 'kind': kind, 'reason': reason,
                                'price_range': rng, 'tier': tier, 'group': group, 'price_follow': pf,
                                'anchor_role': anchor_slot['name'],
                                'anchor_match': amatch or aany,
                                'anchor_exclude': list(anc.get('exclude_any') or [])})
                print('  [固定套] %s %s（%s）跳过：%s' % (fid, name, tier, reason))
                continue
            out.append({
                'name': name, 'scene': str(src.get('scene') or ''),
                'desc': str(src.get('desc') or ''),
                'tier': tier,
                'slots': slots,
                'price': price, 'other': dict(src.get('other') or {}),
                'exclude': list(src.get('exclude') or []),
                # 固定套是用户点名的锚点组合，允许跨簇，但必须在配置里写明白（会被披露）
                'clusters': src.get('clusters'),
                'max_sets': int(num(src.get('max_sets')) or 1),
                'hot': list(src['hot_pairs']) if 'hot_pairs' in src else hot_default,
                'hot_bonus': bonus, 'hot_cap': cap,
                'explicit': True, 'fixed': True, 'fixed_id': fid, 'fixed_group': group,
                # 跟随档位披露：None = 旧机制（json 写死价）
                'price_follow': pf,
                'anchor': {'role': anchor_slot['name'], 'match': amatch, 'any': aany,
                           'exclude_any': list(anc.get('exclude_any') or []),
                           'note': str(anc.get('note') or '')},
            })
            # 2026-12-12 实测驱动：扩展 slots 只对 dynamic 套挂载；2026-12-13 起春节 F01-F03 也声明，未声明的套零回归
            if expand_slots_for_blk is not None:
                # expand_slots 保留最后一级（兼容旧读法），expand_slots_list 存完整梯度
                out[-1]['expand_slots'] = expand_slots_for_blk[-1]
                out[-1]['expand_slots_list'] = expand_slots_for_blk
    return out, skipped


def always_fixed_blocks(rules, base):
    """常驻固定套（assets/fixed.sets.json）：不看任务主题，每次生成方案都追加。

    用户 2026-11-22 要求「使用上海品牌的产品出一套」，且这条不是春节专属，
    所以不套用春节主题闸门；锚点缺货同样跳过并披露，绝不换品牌顶替。
    """
    cfg = rules.get('fixed_always') or {}
    if not cfg.get('enabled'):
        return [], [], False, '本次关闭（配置 enabled=false 或命令行 --no-always-sets）'
    entries = cfg.get('sets') or []
    if not entries:
        return [], [], False, '配置里没有 sets'
    blocks, skipped = fixed_blocks(rules, base, entries=entries, group='always')
    return blocks, skipped, True, '常驻固定套（每次生成方案都出 1 套）'


def brand_fixed_blocks(rules, base):
    """品牌锚点固定套（用户 2026-12-01）：上海专题只出紫燕，其余任务出科尔沁+袋鼠先生。

    与春节三条固定套（F01 周黑鸭等）、常驻上海套（S01）完全独立，互不顶替。
    """
    cfg = rules.get('fixed_brand') or {}
    if not cfg.get('enabled'):
        return [], [], False, '本次关闭（配置 enabled=false 或命令行 --no-brand-sets）'
    entries = cfg.get('selected') or []
    if not entries:
        return [], [], False, '本主题没有匹配的锚点固定套（%s）' % (cfg.get('theme') or '-')
    blocks, skipped = fixed_blocks(rules, base, entries=entries, group='brand')
    return blocks, skipped, True, ('品牌锚点固定套（%s：%s）'
                                   % (cfg.get('theme'), cfg.get('reason') or '-'))


def anchor_scene_blocks(rules, base):
    """场景化锚点套（用户 2026-12-11）：主品=周黑鸭/袋鼠先生/特诺娜，配品随场景槽位，
    只在该主品亲和簇与场景簇匹配时出1套。默认关，rules.other.anchor_scene_sets=true 启用。

    实现复用 fixed_blocks()：为每个锚点按其亲和场景构造一个临时 entry（anchor=主品、
    slots=该场景的配品槽），用 entry 级 _tier_filter 限定只在匹配档位展开，预算/QC/render
    全部走既有固定套通道，零重复逻辑。
    """
    o = rules.get('other') or {}
    if not o.get('anchor_scene_sets'):
        return [], [], False, '未启用（rules.other.anchor_scene_sets 未开）'
    try:
        cfg = json.loads(ANCHOR_SCENE_FILE.read_text(encoding='utf-8'))
    except FileNotFoundError:
        return [], [], True, '配置文件缺失：%s' % ANCHOR_SCENE_FILE
    if not cfg.get('enabled', True):
        return [], [], True, '配置 enabled=false'
    # 有 tier+price 的场景 = 可跟随档位；每个场景的 clusters 决定锚点亲和
    tier_scens = tier_follow_scenarios(rules)
    scenarios = [s for s in (rules.get('category', {}).get('scenarios') or [])
                 if s.get('tier') and (s.get('price') or {}).get('sum_min') is not None]
    entries = []
    matched_log = []
    # 同一场景可被多个不同锚点共用（各自主品不同、各出1套）；去重只针对「同一锚点
    # 在同一 tier 多场景被 fixed_blocks 重复展开」，用下面的 _scene_name 精确收窄解决。
    for anc in (cfg.get('anchors') or []):
        aff = set(anc.get('affinity_clusters') or [])
        # 找亲和簇交集的场景（取第一个匹配）
        hit = None
        for s in scenarios:
            sc = set(str(x) for x in (s.get('clusters') or []))
            if sc & aff:
                hit = s
                break
        if not hit:
            matched_log.append('%s:无匹配场景' % anc.get('id'))
            continue
        scene_key = str(hit.get('name'))
        # 配品槽优先用锚点自带的 slots（显式、避开同族、控制件数），否则退回场景 slots
        src_slots = anc.get('slots') or hit.get('slots') or []
        scene_slots = [dict(x) for x in src_slots]
        entry = {
            'id': str(anc.get('id')),
            'name': str(anc.get('name') or anc.get('id')),
            'when': 'non_shanghai',
            'scene': str(hit.get('scene') or ''),
            'desc': str(anc.get('desc') or ''),
            'anchor': dict(anc.get('anchor') or {}),
            'slots': scene_slots,
            'clusters': list(hit.get('clusters') or []),
            'max_sets': int(num(anc.get('max_sets')) or 1),
            '_tier_filter': str(hit.get('tier')),
            '_scene_name': scene_key,
        }
        entries.append(entry)
        matched_log.append('%s→%s·%s' % (anc.get('id'), hit.get('tier'), hit.get('name')))
    if not entries:
        return [], [], True, '无锚点匹配到场景（%s）' % '；'.join(matched_log)
    blocks, skipped = fixed_blocks(rules, base, entries=entries, group='anchor_scene')
    # fixed_blocks 按 tier 展开：同一 tier 有多个场景时会重复展开。这里按「锚点 id→命中
    # 场景名」精确收窄：price_follow.tier_scene 是场景 name（跟随档位模式），只保留命中的那条。
    scene_of = {e['id']: e.get('_scene_name') for e in entries}
    def _keep(b):
        sn = scene_of.get(str(b.get('fixed_id')))
        if not sn:
            return False
        pf = b.get('price_follow') or {}
        pf_sn = str(pf.get('tier_scene') or '')
        return pf_sn == sn or str(b.get('tier')) == sn
    blocks = [b for b in blocks if _keep(b)]
    skipped = [s for s in skipped
               if not scene_of.get(str(s.get('id')))
               or str(((s.get('price_follow') or {}).get('tier_scene'))) == scene_of.get(str(s.get('id')))]
    return blocks, skipped, True, ('场景化锚点套（%s）' % '；'.join(matched_log))


def bkey(r):
    ks = sorted(r.get('_brand_keys') or [])
    return ks[0] if ks else ''


def content_sig(pids, by_pid, field):
    """同品牌+同价+同细分的组合视为雷同方案（不同 SKU 同价重复录入）"""
    return tuple(sorted((bkey(by_pid[p]), round(by_pid[p][field], 1), by_pid[p]['_subcat'])
                        for p in pids))


def enumerate_found(slot_list, rules, min_rest, max_rest, hot=None,
                    hot_bonus=HOT_PAIR_BONUS, hot_cap=HOT_PAIR_CAP, gate=None,
                    fb_pack=None):
    """DFS 枚举：五类门槛（件数 / 价格 / 场景簇 / 套内重复 / 倍率）+ 打分

    fb_pack（2026-12-11 降级放宽 L3 专用）：{'min_gift': 1, 'gift_slots': [槽位序号]}。
    礼品装降级后的枚举层硬校验——每套至少 1 件礼盒装、gift_slots 槽位内的件必须
    全礼盒（主槽照卡）。默认 None = 完全走旧口径，行为逐字节不变。"""
    p, o, c = rules['price'], rules['other'], rules['category']
    field = p['field']
    cap = int(o['max_eval'])
    min_items, max_items = int(o['min_items']), int(o['max_items'])
    stats = {'evaluated': 0, 'price_range': 0, 'ratio': 0, 'brand_dup': 0,
             'subcat_dup': 0, 'nature_dup': 0, 'scene_mix': 0, 'item_count': 0,
             'market_sum_tier': 0, 'fb_pack': 0, 'staple_share': 0,
             'standard_cap': 0, 'passed': 0}
    found = []
    gate_mode = (gate or {}).get('mode') or 'off'
    gate_allowed = set((gate or {}).get('allowed') or [])

    def brand_overlap(items):
        used = set()
        for x in items:
            ks = x.get('_brand_keys') or set()
            if ks & used:
                return True
            used |= ks
        return False

    def dfs(i, chosen, acc):
        if stats['evaluated'] >= cap:
            return
        if i == len(slot_list):
            stats['evaluated'] += 1
            items = [x for _, u in chosen for x in u]
            if not (min_items <= len(items) <= max_items):
                stats['item_count'] += 1
                return
            tot = sum(x[field] for x in items)
            if not (p['sum_min'] <= tot <= p['sum_max']):
                stats['price_range'] += 1
                return
            # 标品上限（2026-12-16 新默认，三端硬约束之一）：
            # 每套中「标品」（_mark_level==3，既非独家也非入仓）件数 ≤ floor(本套件数×standard_cap_ratio)。
            # 按本套实际件数算，不用全局 max_items(99)。设 0/null 关闭。QC 同口径独立复算。
            _std_ratio = num(o.get('standard_cap_ratio'))
            if _std_ratio is not None and _std_ratio > 0:
                _std_cap = int(len(items) * float(_std_ratio))
                _n_std = sum(1 for x in items if int(x.get('_mark_level', 1) or 0) == 3)
                if _n_std > _std_cap:
                    stats['standard_cap'] += 1
                    return
            # 粮油结构约束（固定口径 66，2026-12-14）：两种口径都可配，缺省不判。
            #   金额口径 staple_share_min/max：粮油 Σ集采价 ÷ 本套 Σ集采价（品质感看这个）；
            #   件数口径 staple_count_min/max：粮油件数 ÷ 本套件数（「实惠粮油为主」看这个——
            #     粮油本身单价低，金额占比天然上不去，用金额卡 55% 会把实惠套卡死）。
            # 让「以粮油为主 / 少量搭配 / 不搭配粮油」成为可验证的规则，而不是靠件数猜。
            _ss_min, _ss_max = num(o.get('staple_share_min')), num(o.get('staple_share_max'))
            _sc_min, _sc_max = num(o.get('staple_count_min')), num(o.get('staple_count_max'))
            if (_ss_min is not None or _ss_max is not None
                    or _sc_min is not None or _sc_max is not None):
                _n_st = sum(1 for x in items if x.get('_staple'))
                _bad = False
                if _ss_min is not None or _ss_max is not None:
                    _st = sum(x[field] for x in items if x.get('_staple'))
                    _sh = (_st / tot) if tot else 0.0
                    if ((_ss_min is not None and _sh < float(_ss_min) - 1e-9) or
                            (_ss_max is not None and _sh > float(_ss_max) + 1e-9)):
                        _bad = True
                if not _bad and (_sc_min is not None or _sc_max is not None):
                    _cs = (_n_st / len(items)) if items else 0.0
                    if ((_sc_min is not None and _cs < float(_sc_min) - 1e-9) or
                            (_sc_max is not None and _cs > float(_sc_max) + 1e-9)):
                        _bad = True
                if _bad:
                    stats['staple_share'] += 1
                    return
            # 场景簇（最高优先级，用户 2026-11-24）：一套方案只服务一个场景。
            # 米面粮油（staple）与坚果糕点肉休食饮料（snack）同套即作废，不看倍率多少。
            if gate_mode in ('subset', 'single'):
                ks = [x.get('_cluster') for x in items if x.get('_cluster')]
                if gate_mode == 'subset':
                    if any(k not in gate_allowed for k in ks):
                        stats['scene_mix'] += 1
                        return
                elif len(set(ks)) > 1:
                    stats['scene_mix'] += 1
                    return
            if len({x['_pid'] for x in items}) < len(items):
                stats['brand_dup'] += 1
                return
            # 套内品牌不重复：按归一化品牌集合判，多品牌单元格拆分后任一同名即算重复
            if o['brand_unique_in_set'] and brand_overlap(items):
                stats['brand_dup'] += 1
                return
            # 套内品名不重复
            if o['name_unique_in_set'] and len({x['_name_key'] for x in items}) < len(items):
                stats['brand_dup'] += 1
                return
            # 套内性质族不重复（用户 2026-11-22，2026-11-25 升为最高优先级，与场景簇并列）：
            # 同一个方案里不放同性质的产品。不只看【大类】——按【品名】判定
            # （阿胶糕＝烘焙糕点、猪肉脯≠焙烤食品），判不出来的退回大类原值，
            # 等价于旧的 unique_subcat，不会因判不出而放宽。这条没有放宽通道，违规整套作废。
            if c.get('unique_nature', True):
                fams = [x.get('_nature') for x in items if x.get('_nature')]
                if len(set(fams)) < len(fams):
                    stats['nature_dup'] += 1
                    return
            elif c['unique_subcat'] and len({x['_subcat'] for x in items}) < len(items):
                stats['subcat_dup'] += 1
                return
            m = sum(x['市场价'] for x in items)
            if not tot or m / tot < p['ratio_min']:
                stats['ratio'] += 1
                return
            if not (p['market_sum_min'] <= m <= p['market_sum_max']):
                # 2026-12-09 固定口径 32：这一分支含档位市场价硬门槛被卡的组合，单独留痕；
                # 派生下限已在 block_rules 算好并写进 market_sum_min，这里只判不算。
                stats['market_sum_tier'] += 1
                return
            # 降级放宽 L3 的枚举层硬校验（默认 fb_pack=None 不进入）：
            # 每套至少 1 件礼盒装 + gift_slots 槽位内的件必须全礼盒（主槽照卡）。
            if fb_pack:
                n_gift = 0
                slot_gift_bad = False
                # FAIL①（2026-12-11）：fb_pack.gift_slots 的语义是「配置槽位序」
                # （blk.slots 原始顺序，L3 写死 [0]=首槽/主槽）。layout 会按最低可凑价
                # 重排 slot_list，若直接用排序后的下标 j 校验，首槽礼盒硬校验会错卡到
                # 排序后的第 0 槽（L7 重枚举里搭配件常比主件便宜，恰好逃过校验）。
                # 必须经 _fb_orig_idx（solve_block.layout 排序前标注）映射回配置序。
                for j, (_cnt, unit) in enumerate(chosen):
                    _orig_j = slot_list[j].get('_fb_orig_idx', j) if j < len(slot_list) else j
                    for x in unit:
                        if is_gift_product(x, rules):
                            n_gift += 1
                        elif _orig_j in (fb_pack.get('gift_slots') or []):
                            slot_gift_bad = True
                if slot_gift_bad or n_gift < int(fb_pack.get('min_gift') or 1):
                    stats['fb_pack'] += 1
                    return
            sc, ratio, hits = score_set(items, rules, hot, hot_bonus, hot_cap)
            stats['passed'] += 1
            n_mk = sum(1 for x in items if x.get('_mark_level') == 0) if o.get('mark_prefer') else 0
            n_tiers = len(o.get('mark_tiers') or [])
            level_counts = mark_counts(items) if o.get('mark_prefer') else {}
            found.append({'pids': [x['_pid'] for x in items],
                          'roles': [slot_list[j]['name'] for j in range(len(slot_list))
                                    for _ in chosen[j][1]],
                          'score': round(sc, 4), 'ratio': round(ratio, 3),
                          'sum_k': round(tot, 2), 'sum_m': round(m, 2),
                          'marked': n_mk, 'n_items': len(items),
                          'level_counts': level_counts,
                          'tier_key': tier_count_key(items, n_tiers) if n_tiers else (),
                          'hot': hits})
            return
        for _, unit in slot_list[i]['units']:
            add = sum(x[field] for x in unit)
            if acc + add > p['sum_max']:
                break
            if acc + add + min_rest[i + 1] > p['sum_max']:
                continue
            # 下界剪枝：即便后面全取最贵件也够不到 sum_min，这条分支直接放弃
            if acc + add + max_rest[i + 1] < p['sum_min']:
                continue
            chosen.append((0, unit))
            dfs(i + 1, chosen, acc + add)
            chosen.pop()

    dfs(0, [], 0)
    return found, stats


def enumerate_found_cpsat(slot_list, rules, min_rest, max_rest, hot=None,
                          hot_bonus=HOT_PAIR_BONUS, hot_cap=HOT_PAIR_CAP, gate=None,
                          fb_pack=None):
    """CP-SAT 引擎（2026-12-13）：与 enumerate_found 同签名、同返回结构。

    用 Google OR-Tools 的 CP-SAT 求解器枚举「全部」满足五类门槛的可行组合——
    不设 DFS 的 max_eval 截断、分支定界保证不遗漏，再复用 score_set 打分排序。
    供 solve_block 通过 rules.other.engine 无缝切换；DFS 路径不 import ortools。
    min_rest / max_rest 是 DFS 的价格剪枝辅助，CP-SAT 由约束传播自动剪枝，仅保留签名。
    """
    from ortools.sat.python import cp_model  # 延迟导入：DFS 路径零依赖

    p, o, c = rules['price'], rules['other'], rules['category']
    field = p['field']
    min_items, max_items = int(o['min_items']), int(o['max_items'])
    gate_mode = (gate or {}).get('mode') or 'off'
    gate_allowed = set((gate or {}).get('allowed') or [])
    fb_gift_slots = set(int(x) for x in (fb_pack.get('gift_slots') or [])) if fb_pack else set()
    fb_min_gift = int(fb_pack.get('min_gift') or 1) if fb_pack else 0
    SCALE = 1000  # 价格整数化精度（到 0.001 元）

    def kprice(x):
        return int(round(float(x) * SCALE))

    # ---- 预筛 unit：unit 内部即违法的直接丢弃，CP-SAT 只处理跨 unit 约束 ----
    def unit_brand_overlap(items):
        used = set()
        for x in items:
            ks = x.get('_brand_keys') or set()
            if ks & used:
                return True
            used |= ks
        return False

    def unit_ok(items):
        if len({x['_pid'] for x in items}) < len(items):
            return False
        if o['brand_unique_in_set'] and unit_brand_overlap(items):
            return False
        if o['name_unique_in_set'] and len({x['_name_key'] for x in items}) < len(items):
            return False
        if c.get('unique_nature', True):
            fams = [x.get('_nature') for x in items if x.get('_nature')]
            if len(set(fams)) < len(fams):
                return False
        elif c['unique_subcat'] and len({x['_subcat'] for x in items}) < len(items):
            return False
        return True

    slots = []
    for s in slot_list:
        units = [(cnt, unit) for (cnt, unit) in s['units'] if unit_ok(unit)]
        slots.append({'name': s['name'], 'units': units,
                      'role': s.get('role', ''),
                      '_fb_orig_idx': s.get('_fb_orig_idx')})

    total_space = 1
    for s in slots:
        total_space *= (len(s['units']) if s['units'] else 0)

    _empty = {'evaluated': 0, 'price_range': 0, 'ratio': 0, 'brand_dup': 0,
              'subcat_dup': 0, 'nature_dup': 0, 'scene_mix': 0, 'item_count': 0,
              'market_sum_tier': 0, 'fb_pack': 0, 'passed': 0, 'engine': 'cpsat',
              'solver_status': 'NO_UNITS', 'solutions': 0}
    if total_space == 0:
        return [], _empty

    model = cp_model.CpModel()

    # ---- 决策变量：每槽恰好选一个 unit ----
    vars_by_slot = []
    for j, s in enumerate(slots):
        xs = [model.NewBoolVar('s%d_%d' % (j, u)) for u in range(len(s['units']))]
        model.AddExactlyOne(xs)
        vars_by_slot.append(xs)

    # ---- 件数门槛 ----
    expr_count = sum(len(unit[1]) * v
                     for s, xs in zip(slots, vars_by_slot)
                     for unit, v in zip(s['units'], xs))
    model.Add(expr_count >= min_items)
    model.Add(expr_count <= max_items)

    # ---- 标品上限（2026-12-16 新默认，三端硬约束之二：CP-SAT 路径）----
    # 每套标品（_mark_level==3）件数 ≤ floor(本套实际件数 × standard_cap_ratio)；
    # 用槽位实际件数算，不用全局 max_items。与 DFS / QC 同口径，设 0/null 关闭。
    _std_ratio = num(o.get('standard_cap_ratio'))
    if _std_ratio is not None and _std_ratio > 0:
        _n_items = sum(len(s['units'][0][1]) if s['units'] else 0 for s in slots)
        _std_cap = int(_n_items * float(_std_ratio))
        _std_expr = sum(sum(1 for x in unit[1]
                            if int(x.get('_mark_level', 1) or 0) == 3) * v
                        for s, xs in zip(slots, vars_by_slot)
                        for unit, v in zip(s['units'], xs))
        model.Add(_std_expr <= _std_cap)

    # ---- 价格门槛（sum_min ~ sum_max）----
    expr_price = sum(sum(kprice(x[field]) for x in unit[1]) * v
                     for s, xs in zip(slots, vars_by_slot)
                     for unit, v in zip(s['units'], xs))
    if float(p['sum_min']) > 0:
        model.Add(expr_price >= kprice(p['sum_min']))
    if float(p['sum_max']) < 1e8:
        model.Add(expr_price <= kprice(p['sum_max']))

    # ---- 倍率门槛 + 档位市场价门槛（线性化）----
    expr_market = sum(sum(kprice(x['市场价']) for x in unit[1]) * v
                      for s, xs in zip(slots, vars_by_slot)
                      for unit, v in zip(s['units'], xs))
    if float(p['ratio_min']) > 0:
        # m >= ratio_min * s  ⟺  SCALE*m1000 >= round(ratio_min*SCALE)*s1000
        R = int(round(float(p['ratio_min']) * SCALE))
        model.Add(SCALE * expr_market >= R * expr_price)
    if float(p['market_sum_min']) > 0:
        model.Add(expr_market >= kprice(p['market_sum_min']))
    if float(p['market_sum_max']) < 1e8:
        model.Add(expr_market <= kprice(p['market_sum_max']))

    # ---- 套内不重复（at-most-one 分组，跨 unit；unit 内部已预筛合法）----
    def add_at_most_one(keyfn):
        groups = {}
        for s, xs in zip(slots, vars_by_slot):
            for unit, v in zip(s['units'], xs):
                for key in keyfn(unit[1]):
                    groups.setdefault(key, []).append(v)
        for vs in groups.values():
            if len(vs) > 1:
                model.Add(sum(vs) <= 1)

    add_at_most_one(lambda items: {x['_pid'] for x in items})
    if o['brand_unique_in_set']:
        add_at_most_one(lambda items:
                        set().union(*[x.get('_brand_keys') or set() for x in items])
                        if items else set())
    if o['name_unique_in_set']:
        add_at_most_one(lambda items: {x['_name_key'] for x in items})
    if c.get('unique_nature', True):
        add_at_most_one(lambda items: {x.get('_nature') for x in items if x.get('_nature')})
    elif c['unique_subcat']:
        add_at_most_one(lambda items: {x['_subcat'] for x in items})

    # ---- 场景簇 gate ----
    if gate_mode in ('subset', 'single'):
        if gate_mode == 'subset':
            for s, xs in zip(slots, vars_by_slot):
                for unit, v in zip(s['units'], xs):
                    if any(x.get('_cluster') and x.get('_cluster') not in gate_allowed
                           for x in unit[1]):
                        model.Add(v == 0)
        else:  # single：非空 cluster 集合 size <= 1
            cluster_vars = {}
            for s, xs in zip(slots, vars_by_slot):
                for unit, v in zip(s['units'], xs):
                    for x in unit[1]:
                        k = x.get('_cluster')
                        if k:
                            hv = cluster_vars.get(k)
                            if hv is None:
                                hv = model.NewBoolVar('cluster_%d' % len(cluster_vars))
                                cluster_vars[k] = hv
                            model.Add(v <= hv)
            if cluster_vars:
                model.Add(sum(cluster_vars.values()) <= 1)

    # ---- 降级放宽 L3：礼盒装硬校验 ----
    if fb_pack:
        expr_gift = sum(sum(1 for x in unit[1] if is_gift_product(x, rules)) * v
                        for s, xs in zip(slots, vars_by_slot)
                        for unit, v in zip(s['units'], xs))
        model.Add(expr_gift >= fb_min_gift)
        for s, xs in zip(slots, vars_by_slot):
            if s['_fb_orig_idx'] in fb_gift_slots:
                for unit, v in zip(s['units'], xs):
                    if any(not is_gift_product(x, rules) for x in unit[1]):
                        model.Add(v == 0)

    # ---- 求解：enumerate（枚举全部可行解）或 topk（objective 求 top-K）----
    solver = cp_model.CpSolver()
    solver.parameters.max_time_in_seconds = float(o.get('cpsat_max_time') or 120.0)
    mode = str(o.get('cpsat_mode') or 'enumerate').strip().lower()
    solutions = []
    status_name = ''

    if mode == 'enumerate':
        # 枚举全部可行解（适合可行解较少的场景；海量可行解会超时，改用 topk）
        solver.parameters.enumerate_all_solutions = True
        max_sol = int(o.get('cpsat_max_solutions') or 500000)

        class _Rec(cp_model.CpSolverSolutionCallback):
            def on_solution_callback(self):
                sol = [(j, u) for j, xs in enumerate(vars_by_slot)
                       for u, v in enumerate(xs) if self.Value(v)]
                solutions.append(sol)
                if len(solutions) >= max_sol:
                    self.StopSearch()

        status = solver.Solve(model, _Rec())
        status_name = solver.StatusName(status)
    else:
        # topk：objective 驱动求 top-K（score_set 主项的线性近似）。
        # 注意：CP-SAT 每次「证明最优」在大组合空间下昂贵，这里每次 Solve 限时、
        # 接受 FEASIBLE（找到解但未证明全局最优），属近似排序——可行解海量时 DFS 仍更优。
        K = int(o.get('cpsat_topk') or 200)
        per_solve = float(o.get('cpsat_solve_timeout') or 2.0)

        def obj_coeff(unit):
            c = 0
            for x in unit[1]:
                # 倍率主项（price 有界时市场价 ≈ 倍率），整数化
                c += int(round(float(x['市场价'])))
                # 品牌 tier（TIER_PTS S=1.0/A=0.8/B=0.5，放大 100）
                c += int(round(TIER_PTS.get(x['_tier'], 0.3) * 100))
                # 标记款（独家+入仓）
                if o.get('mark_prefer') and x.get('_mark_level') == 0:
                    c += 50
                # 优先级品牌
                if x.get('品牌') in (o.get('priority_brands') or []):
                    c += 30
            return c

        model.Maximize(sum(obj_coeff(unit) * v
                           for s, xs in zip(slots, vars_by_slot)
                           for unit, v in zip(s['units'], xs)))
        for _k in range(K):
            solver.parameters.max_time_in_seconds = per_solve
            status = solver.Solve(model)
            if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
                status_name = solver.StatusName(status)
                break
            sol = [(j, u) for j, xs in enumerate(vars_by_slot)
                   for u, v in enumerate(xs) if solver.Value(v)]
            solutions.append(sol)
            # 排除当前解（至少一个槽位选不同 unit）
            model.Add(sum(vars_by_slot[j][u] for j, u in sol) <= len(vars_by_slot) - 1)
        else:
            status_name = 'TOP%d_REACHED' % K

    # ---- 复用 score_set 打分，组装与 DFS 完全一致的 found ----
    found = []
    for sol in solutions:
        items = []
        chosen = []
        for s, u in sol:
            cnt, unit = slots[s]['units'][u]
            chosen.append((0, unit))
            items.extend(unit)
        tot = sum(x[field] for x in items)
        m = sum(x['市场价'] for x in items)
        sc, ratio, hits = score_set(items, rules, hot, hot_bonus, hot_cap)
        n_mk = sum(1 for x in items if x.get('_mark_level') == 0) if o.get('mark_prefer') else 0
        n_tiers = len(o.get('mark_tiers') or [])
        level_counts = mark_counts(items) if o.get('mark_prefer') else {}
        found.append({'pids': [x['_pid'] for x in items],
                      'roles': [slot_list[j]['name'] for j in range(len(slot_list))
                                for _ in chosen[j][1]],
                      'score': round(sc, 4), 'ratio': round(ratio, 3),
                      'sum_k': round(tot, 2), 'sum_m': round(m, 2),
                      'marked': n_mk, 'n_items': len(items),
                      'level_counts': level_counts,
                      'tier_key': tier_count_key(items, n_tiers) if n_tiers else (),
                      'hot': hits})

    stats = {'evaluated': total_space, 'price_range': 0, 'ratio': 0,
             'brand_dup': 0, 'subcat_dup': 0, 'nature_dup': 0, 'scene_mix': 0,
             'item_count': 0, 'market_sum_tier': 0, 'fb_pack': 0,
             'passed': len(found), 'engine': 'cpsat',
             'solver_status': status_name,
             'solutions': len(solutions)}
    return found, stats


def apply_low_ratio(found, sub, block, rows):
    """低倍率兜底（用户 2026-11-23 明确要求）。

    有些场景确实凑不出「倍率好看」的组合（整套倍率掉到 2.0 以下）。这时不硬凑一套交差：
      ① 排序改成「知名品牌优先 → 再比市场价性价比」——品牌力撑得住报价和信任，
         比多 0.1 倍率更值钱；评级 S/A、priority_brands 更靠前；
      ② 让 pick_sets 尽量多出 1 套（默认共 2 套），一套品牌优先、一套性价比优先，交用户选。

    软门槛只影响排序与出几套，不动 item_ratio 的 1.2~3.0 硬门槛、也不动 price.ratio_min。
    返回 None = 未触发；触发时返回结论字典（写进 meta.selection.low_ratio 供 QC 与说明页自证）。
    """
    lr = sub.get('low_ratio') or {}
    floor_r = num(lr.get('soft_floor'))
    if not found or floor_r is None or block.get('fixed'):
        return None
    best = max(float(f.get('ratio') or 0) for f in found)
    if best + 1e-9 >= float(floor_r):
        return None
    brand_first = bool(lr.get('brand_first', True))
    alts = int(num(lr.get('alt_sets')) or 0)
    if brand_first:
        pid2 = {r['_pid']: r for r in rows}
        pri = set(norm_key(b) for b in (sub['other'].get('priority_brands') or [])
                  if str(b).strip())

        def bscore(cs):
            pts, hit = [], 0
            for p in cs.get('pids') or []:
                r = pid2.get(p) or {}
                pts.append(TIER_PTS.get(str(r.get('_tier') or ''), 0.3))
                if pri and (brand_parts(r.get('品牌')) & pri):
                    hit = 1
            return (sum(pts) / len(pts) if pts else 0) + 0.05 * hit

        found.sort(key=lambda x: (-round(bscore(x), 4), -float(x.get('ratio') or 0)))
    for i, f in enumerate(found):
        f['low_rank'] = i
    return {'best': round(best, 3), 'floor': float(floor_r),
            'alts': alts, 'brand_first': brand_first,
            'scene': block.get('name') or ''}


def solve_block(sub, rows, groups, strict, block, rows_all=None, gate=None,
                fb_pack=None):
    """对一个场景做完整求解：建槽位 → 枚举 → 春节收敛回退 → 按分数排序。

    每个场景独立预算，所以「理论可达区间」也按场景自己的 price 打；某场景
    一套都出不来不会拖垮别的场景，只在汇报里点名。
    gate 是场景簇闸门（用户 2026-11-24）：subset 已在候选阶段过滤过，
    这里再按 single 模式做叶层校验，保证「一套只能一个场景」。
    fb_pack（降级放宽 L3 专用）透传给 enumerate_found，默认 None 走旧口径。
    """
    p, o, c = sub['price'], sub['other'], sub['category']
    # 固定套以锚点与原有搭配/去重规则为准；新加的“双标签内品牌知名度”只用于普通档位，
    # 避免为了高知名度品牌在固定套里反复选同一条搭配款。
    if block.get('fixed'):
        sub = {**sub, 'other': {**o, 'dual_brand_tier_first': False}}
        p, o, c = sub['price'], sub['other'], sub['category']
    field = p['field']
    enum_fn = (enumerate_found_cpsat if (sub.get('other') or {}).get('engine') == 'cpsat'
               else enumerate_found)
    head = f'  [固定套] {block["name"]}' if block.get('fixed') else f'  [场景] {block["name"]}'
    if block.get('scene'):
        head += f'（{block["scene"]}）'
    print(head)
    if gate:
        print('    场景簇：' + gate_txt(gate))
    if block.get('fixed'):
        anc = block.get('anchor') or {}
        print('    锚点「%s」=%s%s（硬要求，不换别的品牌顶替）'
              % (anc.get('role'), '、'.join(anc.get('match') or anc.get('any') or []),
                 '；排除 ' + '、'.join(anc['exclude_any']) if anc.get('exclude_any') else ''))

    # 固定口径 63①：固定套配槽角色继承——固定套配槽常未声明 role，三层模式下默认
    #   other 全放行，导致坚果/糕点等配品不计品牌唯一、副品复用率飙升（用户 2026-12-13
    #   发现「第二套主品/配品还是一样」）。开关打开且本块是固定套时，按槽名品类关键词
    #   给未声明 role 的槽补 main/sub/other；已显式声明的绝不覆盖。默认关=零回归。
    # 固定口径 64①（2026-12-13 用户拍板）：槽位角色全局自动推断。
    #   原 fixed_slot_role_inherit 只覆盖固定套，主场景槽位仍需手写 role——用户要求
    #   「对所有场景生效」。slot_role_inherit_all=true 时任意场景都按槽名品类关键词补
    #   role，不依赖手写配置。已显式声明的 role 绝不覆盖。
    #   多 main 降级：同一场景按关键词可能推出多个 main（米面三槽全命中 main 词），
    #   而 main 走品牌硬唯一，全 main 实测把配额 4 套砍到 1 套。故只保留槽序首个 main，
    #   其余降为 sub（软分散、可复用），既保住唯一性语义又不砍套。
    if o.get('slot_role_inherit_all') or (o.get('fixed_slot_role_inherit') and block.get('fixed')):
        _kw = o.get('role_inherit_kw') or {}
        def _infer_role(_name):
            _n = str(_name or '')
            for _r in ('main', 'sub', 'other'):
                for _k in (_kw.get(_r) or []):
                    if str(_k) in _n:
                        return _r
            return ''
        _slots2, _changed = [], False
        _main_seen = False
        for _s in (c.get('slots') or []):
            _s2 = dict(_s)
            if not str(_s2.get('role') or '').strip():
                _r = _infer_role(_s2.get('name'))
                if _r:
                    _s2['role'] = _r
                    _changed = True
            if (str(_s2.get('role') or '').strip().lower() == 'main'
                    and o.get('slot_role_inherit_all')):
                # 多 main 降级只在【全局推断模式】启用：固定套沿用旧行为（可多 main），
                # 保证 fixed_slot_role_inherit 既有输出逐字节不变。
                if _main_seen:
                    _s2['role'] = 'sub'
                    _changed = True
                else:
                    _main_seen = True
            _slots2.append(_s2)
        if _changed:
            # 局部副本，绝不污染共享的 c['slots']（固定套分支的 sub/c 可能是浅拷贝）
            sub = {**sub, 'category': {**c, 'slots': _slots2}}
            p, o, c = sub['price'], sub['other'], sub['category']

    slots, season_info, mark_sum = build_slots(rows, sub, groups, strict, rows_all)

    def _main_slot_score(sl):
        """固定口径 62①：给槽位打「主品分」，分高者排到配置首位当主品。
        品牌知名度(主) + 双标签(独家/入仓) + 价内位次(适度，非越高越好)。
        价册无销量字段——销量信号暂不可纳入，等源数据补字段再进权重。
        返回越小越优先。"""
        w = o.get('main_score_weights') or {}
        wt, wd, wp = (float(w.get('tier', 0.5)), float(w.get('dual', 0.3)),
                      float(w.get('price', 0.2)))
        _tier_rank = {t: i for i, t in enumerate(
            [str(x).upper() for x in (o.get('brand_tier_order') or ['S', 'A', 'B'])])}
        all_rows = [r for _, unit in (sl.get('units') or []) for r in unit]
        if not all_rows:
            return 99.0
        best_tier = min((_tier_rank.get(str(r.get('_tier') or '').upper(), 9)
                         for r in all_rows), default=9)
        # 双标签：备注同时含独家/入仓 = 主推款，优先当主品
        dual_n = sum(1 for r in all_rows
                     if '独家' in str(r.get('备注') or '') and '入仓' in str(r.get('备注') or ''))
        dual_ratio = dual_n / len(all_rows)
        # 价格位次：取该槽候选单位均价在全部槽里的相对位次（适中偏高最好，避免最贵款当主品压预算）
        med = sorted(sum(r[field] for r in unit) for _, unit in sl.get('units') or [])
        medv = med[len(med) // 2] if med else 0.0
        return wt * best_tier + wd * (1 - dual_ratio) + wp * min(medv / 1000.0, 1.0)

    def layout(sl):
        # 固定口径 62①：主品智能选——先把打分最高的槽挪到首位，再记配置序。
        # 默认 main_item_auto_pick=False 时完全跳过，历史逐字节不变。
        if o.get('main_item_auto_pick'):
            sl.sort(key=_main_slot_score)
        # FAIL①（2026-12-11）：排序前给每个槽位记下配置槽位序（build_slots 按
        # blk.slots 原始顺序返回），枚举层 fb_pack.gift_slots 校验经 _fb_orig_idx
        # 映射回配置序；重排序后该键跟随槽位 dict 本身，不受 sort 影响。
        for _i, _s in enumerate(sl):
            _s['_fb_orig_idx'] = _i
        sl.sort(key=lambda s: min(sum(x[field] for x in u) for _, u in s['units']))
        mins = [min(sum(x[field] for x in u) for _, u in s['units']) for s in sl]
        maxs = [max(sum(x[field] for x in u) for _, u in s['units']) for s in sl]
        rest = [sum(mins[i:]) for i in range(len(mins))] + [0]
        # 后缀最大值：用于下界剪枝（2026-11-18 加）。
        # 只有上界剪枝时，16 槽×十几款会一路往低价分支深钻，枚举上限内根本到不了叶层。
        rest_max = [sum(maxs[i:]) for i in range(len(maxs))] + [0]
        return rest, rest_max, sum(mins), sum(maxs)

    min_rest, max_rest, lo_sum, hi_sum = layout(slots)
    print(f'    理论可达 {field} 合计: [{lo_sum:.1f}, {hi_sum:.1f}]，本场景要求 '
          f'[{p["sum_min"]}, {p["sum_max"]}]')
    _mst = p.get('_market_sum_tier') or {}
    if _mst.get('enabled'):
        print('    档位市场价门槛【硬】：档位 %s → Σ市场价≥%s（ratio=%s，固定套不豁免）'
              % (block.get('name') or '-', _mst.get('floor'), _mst.get('ratio')))

    found, stats = enum_fn(slots, sub, min_rest, max_rest, block['hot'],
                           block['hot_bonus'], block['hot_cap'], gate,
                           fb_pack=fb_pack)
    if stats.get('engine') == 'cpsat':
        print(f'    [CP-SAT] 穷尽组合空间 {stats["evaluated"]} 个，'
              f'可行解 {stats["solutions"]} 个，状态 {stats["solver_status"]}，'
              f'过门槛 {len(found)} 个')
    else:
        print(f'    枚举 {stats["evaluated"]} 个候选组合，过门槛 {len(found)} 个')
        if stats['evaluated'] >= int(o['max_eval']):
            print(f'    [warn] 触达枚举上限 {o["max_eval"]}，建议收窄 candidate_top 或提高 ratio_min')

    # 首选层收敛太狠导致一套都出不来时，退回「优先加分」模式，不让限定规则把方案数打到 0
    seas_mode = (sub.get('seasonal') or {}).get('mode', 'score') if groups else 'off'
    if not found and strict:
        print('    [warn] 按春节首选层收敛后无可用组合，本场景自动降级为「优先加分」重算')
        seas_mode = 'score(auto)'
        for r in rows:
            r['_pref'] = r.get('_season_level') == 0
        slots, season_info, mark_sum = build_slots(rows, sub, groups, False, rows_all)
        min_rest, max_rest, lo_sum, hi_sum = layout(slots)
        found, stats = enum_fn(slots, sub, min_rest, max_rest, block['hot'],
                               block['hot_bonus'], block['hot_cap'], gate,
                               fb_pack=fb_pack)
        if stats.get('engine') == 'cpsat':
            print(f'    [CP-SAT] 穷尽组合空间 {stats["evaluated"]} 个，'
                  f'可行解 {stats["solutions"]} 个，状态 {stats["solver_status"]}，'
                  f'过门槛 {len(found)} 个')
        else:
            print(f'    枚举 {stats["evaluated"]} 个候选组合，过门槛 {len(found)} 个')

    if not found:
        if hi_sum < p['sum_min'] or lo_sum > p['sum_max']:
            print(f'    [提示] 价格区间不匹配：本场景候选可达 [{lo_sum:.1f}, {hi_sum:.1f}]，'
                  f'场景预算要 [{p["sum_min"]}, {p["sum_max"]}]。调该场景 price 或放宽槽位')
        else:
            print('    [提示] 价格能对上但全被倍率/重复度挡掉：降 ratio_min 或换槽位品类；'
                  '品牌唯一（brand_unique_in_set）与性质族去重（unique_nature）是硬约束、不能放宽')
    if not found and stats.get('scene_mix'):
        print('    [提示] 其中 %d 个候选组合因「一套里混了两个场景的品类」被场景簇规则挡掉：'
              '按场景只留该场景的品类（米面粮油＝厨房刚需，坚果糕点肉休食饮料＝休闲待客）。'
              '要跨簇必须在该场景显式写 clusters 并在交付表披露，别去关规则。'
              % stats['scene_mix'])
    # 粮油结构约束（固定口径 66，2026-12-14）：配了才打印，不配完全沉默。
    _so = sub.get('other') or {}
    _ss_min, _ss_max = num(_so.get('staple_share_min')), num(_so.get('staple_share_max'))
    _sc_min, _sc_max = num(_so.get('staple_count_min')), num(_so.get('staple_count_max'))
    if (_ss_min is not None or _ss_max is not None
            or _sc_min is not None or _sc_max is not None):
        _want = []
        if _ss_min is not None:
            _want.append('金额≥%d%%' % round(float(_ss_min) * 100))
        if _ss_max is not None:
            _want.append('金额≤%d%%' % round(float(_ss_max) * 100))
        if _sc_min is not None:
            _want.append('件数≥%d%%' % round(float(_sc_min) * 100))
        if _sc_max is not None:
            _want.append('件数≤%d%%' % round(float(_sc_max) * 100))
        print('    粮油结构约束（按 Σ%s 计）：要求 %s，挡掉 %d 个候选组合'
              % (p['field'], '、'.join(_want), stats.get('staple_share') or 0))

    found.sort(key=lambda x: -x['score'])
    low = apply_low_ratio(found, sub, block, rows)
    if low:
        print('    [提示] 本场景可达倍率最高 %.2fx < 软门槛 %.2fx：已改按「知名品牌优先 → 市场价性价比」'
              '排序，并尽量多出 1 套备选供选择（用户 2026-11-23 口径）'
              % (low['best'], low['floor']))
    return {'block': block, 'found': found, 'stats': stats, 'slots': slots,
            'season_info': season_info, 'mark': mark_sum, 'sea_mode': seas_mode, 'price': p,
            'brand_relaxed': list((mark_sum or {}).get('brand_relaxed') or []),
            'low': low, 'lo': lo_sum, 'hi': hi_sum}


def pick_sets(results, rules, by_pid):
    """跨场景统一挑方案：场景内配额 + 去重（单品/品名/品牌跨套）。

    去重口径 `other.name_unique_scope`：
      * 不写（默认）：**有场景配了 `tier`（工作表分组）时 = `tier`**（用户 2026-11-30
        定下的默认规则：一张工作表内品名不重复）；没配 tier 时多场景 = `scenario`、
        单场景 = `run`；
      * `run` = 整份交付内品名/单品唯一（传统「同一档位」口径）；
      * `scenario` = 只在同一场景内唯一——多场景一次出表时，各场景预算是各自的档位，
        跨场景复用一个牛奶/一瓶油是正常的，否则后面的场景会被前面吃空品名。
      * `tier` = 同一张工作表（同一 tier 标签）内唯一——按方案分组出表时，一张表含
        多个场景，用户要求同表内品名不重复；同一 tier 内跨场景也去重复用。
    显式写 `run` / `scenario` / `tier` 就按对应口径执行，交付表会如实写明口径。
    """
    o, field = rules['other'], rules['price']['field']
    # min_margin：选套时剔除毛利低于门槛的候选（如负毛利方案）。默认关闭，写 0.15 表示毛利≥15% 才入选。
    _sp = rules['price']
    _mm = num(o.get('min_margin'))
    _mm = None if _mm is None else float(_mm)
    if _mm is not None:
        def margin_ok(cs):
            q = calc_quote(_sp, float(cs['sum_k']), float(cs['sum_m']))
            return bool(q) and (q - float(cs['sum_k'])) / q >= _mm
    else:
        def margin_ok(cs):
            return True
    name_cap = int(o.get('name_max_reuse', 1))
    scope = str(o.get('name_unique_scope') or '')
    if scope not in ('run', 'scenario', 'tier'):
        # 场景模式只看用户配的场景，固定套插队不改变「同档位」口径
        core = [r for r in results if not r['block'].get('fixed')] or results
        # 用户 2026-11-30 默认规则：只要任一场景配了 tier（工作表分组），
        # 就按「同一张工作表内品名唯一」执行，不用每次手写 name_unique_scope=tier。
        if any(r['block'].get('tier') for r in core):
            scope = 'tier'
        else:
            scope = 'scenario' if len(core) > 1 else 'run'

    def scope_key(bi):
        """去重分组键：run=全局(-1)、scenario=场景索引、tier=工作表标签。
        2026-12-13 用户拍板：固定套就是一个普通方案，只要求主品固定——
        跨套品名/单品唯一不再跨越固定套。每个「fixed_id + tier」自成一组，
        固定套之间、固定套与普通方案之间互不占用名额；同一固定套内多套仍唯一。
        套内品名/单品唯一、品牌唯一、倍率、场景簇等硬门槛全部照旧。"""
        blk = results[bi]['block']
        if blk.get('fixed'):
            return ('@fixed', str(blk.get('fixed_id') or bi),
                    str(blk.get('tier') or ''))
        if scope == 'run':
            return -1
        if scope == 'tier':
            return str(blk.get('tier') or blk.get('name'))
        return bi

    # 用户 2026-12-04：品牌唯一的作用域独立于品名——品名可全交付唯一(run)，
    # 品牌只需同一档位内不重复(tier)。默认跟随 scope，rules 可显式指定 brand_unique_scope。
    bscope = str(o.get('brand_unique_scope') or scope)
    def brand_scope_key(bi):
        if bscope == 'run':
            return -1
        if bscope == 'tier':
            return str(results[bi]['block'].get('tier') or results[bi]['block'].get('name'))
        return bi
    # 用户 2026-12-05：双标签品牌同档位不重复。选中含双标签产品的方案后，
    # 该方案双标签产品的品牌在同档位后续方案中整品牌跳过；固定套锚点豁免。
    # auto 有 tier 按 Sheet/tier，否则按套餐场景（scope）；不同档位互不影响。
    dual_unique = bool(o.get('dual_brand_unique', True))
    dual_scope = str(o.get('dual_brand_scope') or 'auto')
    if dual_scope not in ('run', 'scenario', 'tier'):
        core = [r for r in results if not r['block'].get('fixed')] or results
        dual_scope = 'tier' if any(r['block'].get('tier') for r in core) else scope
    def dual_scope_key(bi):
        if dual_scope == 'run':
            return -1
        if dual_scope == 'tier':
            return str(results[bi]['block'].get('tier') or results[bi]['block'].get('name'))
        return bi
    dual_brand_used = {}  # (档位作用域, 归一化品牌) -> 首次使用方案
    # 用户 2026-12-05：同一档位/Sheet前两套非固定方案必须全部为双标签；
    # 第三套起才允许其他四档产品。作用域沿用双标签品牌去重，固定套不计入前两套。
    dual_first_sets = max(0, int(o.get('dual_first_sets', 2)))
    dual_first_meta = {'enabled': dual_first_sets > 0, 'first_sets': dual_first_sets,
                       'scope': dual_scope, 'sets': [], 'violations': []}
    def dual_scope_picked(dscope):
        return sum(1 for pbi, _ in picked
                   if not results[pbi]['block'].get('fixed') and dual_scope_key(pbi) == dscope)
    def all_dual(cset):
        return bool(cset.get('pids')) and all(
            int(by_pid[pid].get('_mark_level', 1)) == 0 for pid in cset['pids'] if pid in by_pid)
    block_cap = int(o['max_sets'])
    total_cap = int(num(o.get('max_sets_total')) or 0) or 10 ** 6
    for res in results:
        q = num(res['block'].get('max_sets'))
        res['quota'] = max(0, min(int(q) if q else block_cap, block_cap))
        # 低倍率兜底（用户 2026-11-23）：该场景可达倍率偏低时，尽量给 2 套让用户挑，
        # 但**不为凑套数去放宽品名复用**——只有确实存在一套品名不冲突的备选，才多出一套。
        low = res.get('low') or {}
        if low and not res['block'].get('fixed') and int(low.get('alts') or 0) >= 2:
            need = min(int(low['alts']), block_cap)
            if res['quota'] < need and res['found']:
                top = res['found'][0]
                names0 = {by_pid[p]['_name_key'] for p in top['pids'] if p in by_pid}
                alt_ok = any(
                    not ({by_pid[p]['_name_key'] for p in cs['pids'] if p in by_pid} & names0)
                    for cs in res['found'][1:])
                low['alts'] = need if alt_ok else 1
                res['quota'] = max(res['quota'], need) if alt_ok else res['quota']

    use_cnt, brand_cnt, name_cnt, sigs = {}, {}, {}, set()
    scene_brand_cnt = {}  # 同一档位内品牌计数（brand_unique_across_sets）
    picked = []
    # 固定口径 64②：主品动态分支下，记录已分配给各套的主品品牌（跨套唯一）。
    _pick_main_brands = set()
    # 固定口径 65：主品单品/品名全局独占——已当主品的 pid 与品名键，其余套不得再选。
    _pick_main_pids = set()
    _pick_main_names = set()
    sub_use_cnt = {}          # pid → 非主品出现套数（口径 65 配套，全局计）
    _used_pids = set()        # 已入选套用到的所有 pid（判「主品是否全新」）
    _all_used_names = set()   # 已入选套用到的所有品名键（防同品名不同规格钻空子）

    def resolve_main_pid(cs, res):
        """裁定本候选套的【主品 pid】，与 gen 输出层同一规则（口径 64⑥ + 65）。

        固定套：锚点槽（block.anchor.role 匹配槽名，取不到才回退 _fb_orig_idx==0）；
        动态分支：按 _main_quality_score 资质排序，取第一件「品牌尚未被主品占用」的品。
        """
        pids = cs.get('pids') or []
        roles = cs.get('roles') or []
        if not pids:
            return None
        blk = res.get('block') or {}
        if blk.get('fixed'):
            anc = str((blk.get('anchor') or {}).get('role') or '')
            tgt = None
            if anc:
                for _s in (res.get('slots') or []):
                    _n = str(_s.get('name') or '')
                    if anc in _n or _n in anc:
                        tgt = _s.get('name')
                        break
            if tgt is None:
                for _s in (res.get('slots') or []):
                    if int(_s.get('_fb_orig_idx', -1)) == 0:
                        tgt = _s.get('name')
                        break
            _i = roles.index(tgt) if (tgt in roles) else 0
            return pids[_i] if _i < len(pids) else None
        _order = sorted(range(len(pids)),
                        key=lambda i: (_main_quality_score(by_pid[pids[i]], o, field), i))
        for _i in _order:
            if by_pid[pids[_i]].get('品牌') not in _pick_main_brands:
                return pids[_i]
        return pids[_order[0]] if _order else None


    # 品名/单品复用的最后兜底（用户 2026-11-22：「优先不同品名不同品牌，其次才是重复」）。
    # 2026-11-25 起「同一档位品名唯一」升为最高优先级：name_unique_hard=True 时
    # 这条兜底对【品名/单品】整条失效——宁可少出几套，也不出重复品名；
    # 只有品牌跨套上限（brand_max_sets）仍按轮次放宽，因为那是另一条规则。
    reuse_from = int(num(o.get('reuse_relax_from')) or 3)
    name_hard = bool(o.get('name_unique_hard', True))
    reuse_on = bool(o.get('reuse_fallback', True)) and not name_hard
    name_cap_fb = max(name_cap, int(num(o.get('name_max_reuse_fallback')) or 2))
    item_cap_fb = max(int(o['item_max_reuse']), int(num(o.get('item_max_reuse_fallback')) or 2))
    relax_used = 0

    def have(bi):
        return sum(1 for x in picked if x[0] == bi)

    # 同一档位展示更多【定制】产品（用户 2026-11-25，最高优先级）：
    # 挑选顺序先按「定制件数多 → 评分高」，而不是纯按评分。硬门槛（倍率/价格/簇/性质族）
    # 已经在枚举阶段卡过，所以这里按定制件数前置不会破坏合规性。
    mark_first = bool(o.get('mark_first', True)) and bool(o.get('mark_prefer'))

    # 用户 2026-12-02：一套里的品牌优先同一知名度等级。
    # 排序键（越小越优先）：(0, S/A/B 序位)=整套同级；(1, 最高级序位)=混级自由搭配。
    # 即：先用最高级 S 凑同级套，S 凑不出用 A，再 B；三级都凑不出才允许混级自由搭配。
    # 这是挑选层的软偏好，不动任何硬门槛（倍率/簇/性质族/品名唯一照旧）。
    tier_group = bool(o.get('brand_tier_group'))
    tier_order = [str(x).upper() for x in (o.get('brand_tier_order') or ['S', 'A', 'B'])]

    def tier_rank(cs):
        if not tier_group:
            return (0, 0)
        ts = {str(by_pid[p].get('_tier') or '').upper() for p in cs['pids'] if p in by_pid}
        ts.discard('')
        if not ts:
            return (1, 9)
        if len(ts) == 1:
            t = next(iter(ts))
            return (0, tier_order.index(t) if t in tier_order else 9)
        # 混级：排在同级套之后，同级内仍按其中最高等级由高到低
        return (1, min((tier_order.index(t) for t in ts if t in tier_order), default=9))

    dual_tier_first = bool(o.get('dual_brand_tier_first', True))
    def pick_dual_key(cs):
        return dual_brand_tier_key(cs.get('pids') or [], by_pid, dual_tier_first)

    # 固定口径 56（2026-12-12 用户明确）：礼盒按套分层——先把「纯礼盒套」全部挑完，
    # 礼盒组合确实凑不出来（被去重/候选耗尽）才用「礼盒+散装」混搭套补位。
    # 背景：L3 降级触发后整块重枚举，原按分数挑会让散装便宜/高倍率的混搭套上位，
    # 变成「每套都混搭」；用户要的是「礼盒组装完、礼盒真组不出才散装搭配」。
    # 落点：仅对 L3 降级块（_fb_gift_downgraded）加排序主键 0=纯礼盒/1=混搭，
    # 非降级块恒 0 → 稳定排序下逐字节不变（回归红线）。只动挑选顺序，不碰任何硬门槛。
    def gift_layer_key(cs, bi):
        if bi is None or not results[bi]['block'].get('_fb_gift_downgraded'):
            return 0
        pids = [p for p in (cs.get('pids') or []) if p in by_pid]
        if not pids:
            return 0
        return 0 if all(is_gift_product(by_pid[pid], rules) for pid in pids) else 1

    for bi, res in enumerate(results):
        if res['block'].get('fixed'):
            # 固定套（上海牌/周黑鸭/特诺娜/纽仕兰/科尔沁/袋鼠先生）锚点是硬要求，不参与同等级挑选
            res['pick_order'] = res['found']
            continue
        if tier_group:
            res['pick_order'] = sorted(
                res['found'], key=lambda x: (gift_layer_key(x, bi), tier_rank(x),
                                            x.get('tier_key') or tier_count_key(
                                                [by_pid[p] for p in x['pids'] if p in by_pid],
                                                len(o.get('mark_tiers') or [])),
                                            pick_dual_key(x),
                                            catalog_set_order(x['pids'], by_pid),
                                            -float(x.get('score') or 0)))
        elif mark_first and not res.get('low'):
            res['pick_order'] = sorted(
                res['found'], key=lambda x: (gift_layer_key(x, bi),
                                            x.get('tier_key') or tier_count_key(
                                                [by_pid[p] for p in x['pids'] if p in by_pid],
                                                len(o.get('mark_tiers') or [])),
                                            pick_dual_key(x),
                                            catalog_set_order(x['pids'], by_pid),
                                            -float(x.get('score') or 0)))
        else:
            res['pick_order'] = sorted(res['found'], key=lambda x: gift_layer_key(x, bi))

    # 用户 2026-11-30：品牌覆盖优先——跨方案挑选时，优先挑「品牌还没出现过」的组合，
    # 让每个品牌都露脸，而不是评分高的洽洽/周黑鸭反复入选。
    # 动态重排：每挑一套后 brand_cnt 变化，所以每次遍历前按当前计数重排。
    # 排序主键：候选里已出现过的品牌数（少者优先）→ 定制件数（多者优先）→ 评分。
    cover_first = bool(o.get('brand_cover_first', True))

    def cset_order(cs, bi=None):
        first_dual_required = (dual_first_sets > 0 and bi is not None
                               and not results[bi]['block'].get('fixed')
                               and dual_scope_picked(dual_scope_key(bi)) < dual_first_sets)
        first_dual_ok = (not first_dual_required) or all_dual(cs)
        bs = [bkey(by_pid[pid]) for pid in cs['pids'] if pid in by_pid]
        reused = sum(1 for b in bs if brand_cnt.get(b, 0) > 0)
        # 同等级优先放在品牌覆盖之前；固定套锚点不参与等级挑选
        tr = ((0, 0) if (bi is not None and results[bi]['block'].get('fixed'))
              else tier_rank(cs))
        priority = cs.get('tier_key') or tier_count_key(
            [by_pid[p] for p in cs['pids'] if p in by_pid], len(o.get('mark_tiers') or []))
        # 四档优先级之后，先比较第0档双标签的品牌知名度，再才轮到品牌覆盖与性价比。
        # 固定套在候选与最终动态重排两处都豁免，避免增加固定套页重复行。
        dkey = ((0, 0, 0, 0) if (bi is not None and results[bi]['block'].get('fixed'))
                else pick_dual_key(cs))
        # 固定口径 56：L3 降级块内纯礼盒套优先于混搭套；非降级块恒 0（逐字节不变）。
        gl = gift_layer_key(cs, bi)
        return (0 if first_dual_ok else 1, gl, tr, priority, dkey, reused,
                catalog_set_order(cs.get('pids') or [], by_pid),
                -int(cs.get('marked') or 0), -float(cs.get('score') or 0))

    for relax in range(8):
        relaxed = reuse_on and relax >= reuse_from
        n_cap = name_cap_fb if relaxed else name_cap
        i_cap = item_cap_fb if relaxed else int(o['item_max_reuse'])
        for bi, res in enumerate(results):
            cand = res.get('pick_order') or res['found']
            if cover_first:
                cand = sorted(cand, key=lambda c: cset_order(c, bi))
            for cset in cand:
                if len(picked) >= total_cap or have(bi) >= res['quota']:
                    break
                pids = cset['pids']
                # 固定口径 65（用户 2026-12-13）：主品单品/品名全局独占。
                #   本套主品必须是「全新」的：没在前面的套里当过任何角色；
                #   本套其余件也不能是前面某套的主品（防「主品→副品」双向复用）。
                if o.get('main_pid_exclusive'):
                    _mp = resolve_main_pid(cset, res)
                    if _mp is None:
                        continue
                    if (_mp in _used_pids
                            or by_pid[_mp]['_name_key'] in _all_used_names):
                        continue
                    if any(_p in _pick_main_pids
                           or by_pid[_p]['_name_key'] in _pick_main_names for _p in pids):
                        continue
                # 固定口径 64②配套：主品动态分支要求「本套存在一件品牌尚未被主品占用的独家品」，
                #   否则该套主品只能落到标品（C03 实测：套内仅海天独家、且海天已是 C02 主品→主品成燕之坊标品）。
                #   与 gen 输出层的主品分配规则保持一致，默认不拦（仅两开关同开时生效）。
                if o.get('main_dynamic_pick') and o.get('main_require_exclusive'):
                    _exq = sorted((by_pid[_p] for _p in pids
                                   if str(by_pid[_p].get('_catalog_exclusive_tag')
                                          or by_pid[_p].get('exclusive_tag') or '').strip() == '是'),
                                  key=lambda _r: _main_quality_score(_r, o, field))
                    if not any(_r.get('品牌') not in _pick_main_brands for _r in _exq):
                        continue
                sig = tuple(sorted(pids))
                if sig in sigs or content_sig(pids, by_pid, field) in sigs:
                    continue
                if not margin_ok(cset):
                    continue
                # 前两套全双标签是硬约束：不够就少出套数，不能落混档产品。
                dscope = dual_scope_key(bi)
                scope_no = dual_scope_picked(dscope) + 1
                require_all_dual = (dual_first_sets > 0 and not results[bi]['block'].get('fixed')
                                    and scope_no <= dual_first_sets)
                if require_all_dual and not all_dual(cset):
                    continue
                # 单品/品名的作用域：整份 or 单个场景。
                # 主品唯一模式下副品允许复用：先定位主品槽（下面品名段也要用），
                # 单品复用只卡主品，副品的单品/品名/品牌均不参与跨套唯一。
                _main_only = bool(o.get('main_item_unique_only'))
                # 固定口径 62②：三层角色 main/sub/other（仅主品唯一模式下生效）。
                # 从槽位配置读 role 字段：main=严格唯一，sub=参与品牌轮换但品名放行，
                # other=完全放行兜底凑套数。未声明 role 的槽沿用旧行为（回退 main_only 二元）。
                _role_tier = bool(_main_only and o.get('role_tier'))
                _slot_role = {}
                for _s in (res.get('slots') or []):
                    _nm = _s.get('name')
                    _slot_role[_nm] = str(_s.get('role') or '').lower()
                _midx = 0
                if _main_only:
                    _mrole = None
                    for _s in (res.get('slots') or []):
                        if int(_s.get('_fb_orig_idx', -1)) == 0:
                            _mrole = _s.get('name')
                            break
                    _roles0 = cset.get('roles') or []
                    _midx = _roles0.index(_mrole) if (_mrole in _roles0) else 0
                # 角色判定：返回 'main'/'sub'/'other'。非三层模式等价于旧 _is_main 二元。
                def _item_role(_i):
                    if not _main_only:
                        return 'main'          # 非主品唯一：全品严格，旧行为
                    if _i == _midx:
                        return 'main'
                    if not _role_tier:
                        return 'other'         # 未开三层：副品全放行=旧二元行为（回归红线）
                    _rn = (cset.get('roles') or [])[_i] if _i < len(cset.get('roles') or []) else ''
                    return _slot_role.get(_rn) or 'other'  # 三层模式下未声明 role 的槽默认 other 放行
                _roles_of = [_item_role(i) for i in range(len(pids))]
                ireuse = [(scope_key(bi), pid) if _roles_of[i] == 'main'
                          else (scope_key(bi), '@sub', sig, i)
                          for i, pid in enumerate(pids)]
                if any(use_cnt.get(k, 0) >= i_cap for k in ireuse):
                    continue
                # 固定口径 65 配套（可选，默认 0=关）：副品也限出现套数。
                #   口径 65 只保证「主品不被当副品用」，副品之间仍可复用（如特诺娜250ml
                #   在 C03/C04 都当副品）。sub_item_max_sets=1 时任一非主品件在同一档位内
                #   最多出现 1 套（≈主品1套+副品1套），再严会明显掉套/降独家比例。
                _sub_cap = int(num(o.get('sub_item_max_sets')) or 0)
                if _sub_cap:
                    # 用「真实主品」（resolve_main_pid）判副品，而不是槽位 role：
                    #   三层模式下坚果/大米等槽 role 常被判成 main，若按 role 判，
                    #   这些槽里的复用件会被当成 main 放过（实测鲜记 P0050 在 C01/C05 都当副品未被拦）。
                    _mpc = resolve_main_pid(cset, res)
                    _subpids = [p for p in pids if p != _mpc]
                    if any(sub_use_cnt.get(p, 0) >= _sub_cap for p in _subpids):
                        continue
                # 用户 2026-11-30：品牌上限真正封顶——原来这里写 `+ relax`，
                # 8 轮放宽把上限从 3 抬到 10，导致洽洽/周黑鸭出 9~10 套。
                # brand_cap_hard 默认开：任何轮次都不放宽；关掉才恢复旧的 +relax 行为。
                bcap = o['brand_max_sets'] if o.get('brand_cap_hard', True) else o['brand_max_sets'] + relax
                # 三层：main 与 sub 都参与品牌上限轮换（sub 要品牌分散）；other 放行
                if any(brand_cnt.get(bkey(by_pid[pid]), 0) >= bcap
                       for i, pid in enumerate(pids)
                       if _roles_of[i] in ('main', 'sub')):
                    continue
                # 同一档位内品名不重复：同品名不同规格也算重复。
                # 主品唯一模式下：main 品名跨套唯一；sub/other 品名放行（sub 只管品牌分散）。
                nkey = [(scope_key(bi), by_pid[pid]['_name_key']) if _roles_of[i] == 'main'
                        else (scope_key(bi), '@sub', sig, i)
                        for i, pid in enumerate(pids)]
                if o.get('name_unique_across_sets') and any(
                        name_cnt.get(k, 0) >= n_cap for k in nkey):
                    continue
                # 同一档位内品牌不重复（用户 2026-11-24）：品牌键按作用域计数，
                # 硬约束——不被 reuse_fallback 的 relax 放宽，确保"展示更多不同品牌"。
                # 2026-12-04：支持场景块 other.brand_unique_across_sets 单独开（120 档点名要
                # 每套不同品牌），其他档位维持软轮换，避免 180/480 档因品牌池不够砍套数。
                bu = results[bi]['block'].get('other') or {}
                brand_uniq = bu.get('brand_unique_across_sets')
                if brand_uniq is None:
                    brand_uniq = o.get('brand_unique_across_sets')
                if brand_uniq:
                    # 三层：brand_unique_across_sets 是【硬唯一】，只给 main。
                    # sub 要的是【软分散】——走下面的 brand_cnt 上限轮换（可被 relax 放宽），
                    # 不走硬唯一，否则品牌池浅的档位（如礼品油）会直接砍穿套数。other 放行。
                    bk_scene = [(brand_scope_key(bi), bkey(by_pid[pid]))
                                if _roles_of[i] == 'main'
                                else ('@sub', sig, i)
                                for i, pid in enumerate(pids)]
                    if any(scene_brand_cnt.get(k, 0) >= 1 for k in bk_scene):
                        continue
                # 双标签品牌同档位硬跳过（2026-12-05）：固定套不参与、也不封锁品牌。
                if dual_unique and not results[bi]['block'].get('fixed'):
                    dscope = dual_scope_key(bi)
                    blocked = []
                    for i, pid in enumerate(pids):
                        if _main_only and _roles_of[i] != 'main':   # 主品唯一模式：只有 main 参与双标签品牌封锁
                            continue
                        for bk in (by_pid[pid].get('_brand_keys') or []):
                            if (dscope, bk) in dual_brand_used:
                                blocked.append(bk)
                    if blocked:
                        continue
                if relaxed:
                    relax_used = max(relax_used, relax)
                sigs.add(sig)
                sigs.add(content_sig(pids, by_pid, field))
                for i, (pid, ik, k) in enumerate(zip(pids, ireuse, nkey)):
                    use_cnt[ik] = use_cnt.get(ik, 0) + 1
                    # 三层：main/sub 的品牌计入（sub 据此分散）；other 放行走哨兵键。
                    _bk = bkey(by_pid[pid]) if _roles_of[i] in ('main', 'sub') else ('@sub', sig, i)
                    brand_cnt[_bk] = brand_cnt.get(_bk, 0) + 1
                    name_cnt[k] = name_cnt.get(k, 0) + 1
                    if brand_uniq:
                        sbk = ((brand_scope_key(bi), bkey(by_pid[pid]))
                               if _roles_of[i] == 'main' else ('@sub', sig, i))
                        scene_brand_cnt[sbk] = scene_brand_cnt.get(sbk, 0) + 1
                if dual_unique and not results[bi]['block'].get('fixed'):
                    dscope = dual_scope_key(bi)
                    for pid in pids:
                        if int(by_pid[pid].get('_mark_level', 1)) != 0:
                            continue
                        for bk in (by_pid[pid].get('_brand_keys') or []):
                            dual_brand_used.setdefault((dscope, bk), len(picked) + 1)
                picked.append((bi, cset))
                # 固定口径 65：登记本套主品 pid/品名 + 本套用到的全部 pid/品名，
                # 后续套不再允许拿它当主品，也不再允许把它当副品（主品全份独占）。
                if o.get('main_pid_exclusive'):
                    _mpick = resolve_main_pid(cset, res)
                    if _mpick:
                        cset['main_pid'] = _mpick
                        _pick_main_pids.add(_mpick)
                        _pick_main_names.add(by_pid[_mpick]['_name_key'])
                        # 主品品牌也要登记：否则固定套锚点/动态主品的实际品牌没进集合，
                        # 后面套会再用同一品牌当主品（实测零食 C02/C04/C05 主品全是纽仕兰）。
                        _pick_main_brands.add(by_pid[_mpick].get('品牌'))
                    if _mpick and int(num(o.get('sub_item_max_sets')) or 0):
                        # 必须复用上面的 _mpick，不能重新 resolve：登记完主品品牌后
                        # _pick_main_brands 已含本套主品品牌，再 resolve 会返回「第二选择」，
                        # 把真正的主品误算成副品、把副品漏计（实测零食 C04 旺旺 P0040 漏计）。
                        for _p2 in pids:
                            if _p2 != _mpick:
                                sub_use_cnt[_p2] = sub_use_cnt.get(_p2, 0) + 1
                    _used_pids.update(pids)
                    _all_used_names.update(by_pid[_p]['_name_key'] for _p in pids if _p in by_pid)
                # 固定口径 64②：登记本套将占用的主品品牌，供后续套的独家主品校验。
                #   口径 65 开启时由上面的实际主品登记接管（那才是真正会标★的品牌），
                #   这里不再按「资质最优独家」预占，避免占错品牌把候选池白白收窄
                #   （实测零食 C02 预占洽洽、真正的锚点主品纽仕兰没登记 → C04/C05 又拿纽仕兰当主品）。
                if (o.get('main_dynamic_pick') and o.get('main_require_exclusive')
                        and not o.get('main_pid_exclusive')):
                    _exq = sorted((by_pid[_p] for _p in pids
                                   if str(by_pid[_p].get('_catalog_exclusive_tag')
                                          or by_pid[_p].get('exclusive_tag') or '').strip() == '是'),
                                  key=lambda _r: _main_quality_score(_r, o, field))
                    if _exq:
                        _pick_main_brands.add(_exq[0].get('品牌'))
                if not results[bi]['block'].get('fixed'):
                    dual_first_meta['sets'].append({
                        'scene_index': bi + 1, 'scene': results[bi]['block'].get('name'),
                        'scope': str(dscope), 'scope_set_no': scope_no,
                        'all_dual': all_dual(cset), 'required_all_dual': require_all_dual,
                        'items': len(cset['pids'])})
                    if require_all_dual and not all_dual(cset):
                        dual_first_meta['violations'].append(scope_no)
        if len(picked) >= total_cap:
            break
        if all(have(bi) >= res['quota'] for bi, res in enumerate(results)):
            break
    # 排序：默认按倍率（同分档内高倍率优先）；低倍率场景按「知名品牌优先」的既定顺序
    # （low_rank 由 apply_low_ratio 打，已按品牌强度排过，这里别再用倍率打乱）。
    # 2026-12-05：启用「前两套全双标签」时必须保留挑选顺序——否则按倍率重排会把
    # 第三套起的混档产品挪回前两套，破坏用户看到的方案序号与硬约束。
    if dual_first_sets > 0:
        picked.sort(key=lambda x: x[0])  # stable：同场景保留挑选顺序
    elif o.get('rank_by_brand_tier'):
        # 用户 2026-12-04：档位内按套均品牌等级降序（S>A>B），倍率退出排序键
        def _tier_avg(cs):
            ts = [TIER_PTS.get(str(by_pid[p].get('_tier') or '').upper(), 0.3)
                  for p in cs['pids'] if p in by_pid]
            return sum(ts) / len(ts) if ts else 0
        picked.sort(key=lambda x: (x[0], x[1]['low_rank'] if x[1].get('low_rank') is not None
                                   else -_tier_avg(x[1])))
    else:
        picked.sort(key=lambda x: (x[0], x[1]['low_rank'] if x[1].get('low_rank') is not None
                                   else -x[1]['ratio']))
    by_pid_name = {pid: by_pid[pid]['品名'] for pid in by_pid}
    name_dups = sorted(k[1] for k, v in name_cnt.items() if v > 1)
    item_dups = sorted(by_pid_name.get(k[1], k[1]) for k, v in use_cnt.items() if v > 1)
    # 品名唯一是最高优先级 → 配额填不满时如实记「少出了几套」，不许悄悄放宽复用。
    # 只在「本场景确实有候选组合、却没被选中」时才算；一套候选都没有属于预算/门槛问题，另行提示。
    shortfall = []
    for bi, res in enumerate(results):
        q, got = int(res.get('quota') or 0), have(bi)
        if q > got and res.get('found') and not res['block'].get('fixed'):
            shortfall.append({'scene': res['block'].get('name') or '场景%d' % (bi + 1),
                              'quota': q, 'got': got})
    n_item = n_mark = 0
    for bi, cs in picked:
        n_item += len(cs['pids'])
        n_mark += int(cs.get('marked') or 0)
    reuse = {'scope': scope, 'relax_level': relax_used, 'name_dups': name_dups,
             'item_dups': item_dups, 'name_hard': name_hard, 'shortfall': shortfall,
             'marked_items': n_mark, 'items': n_item,
             'brand_cap_hard': bool(o.get('brand_cap_hard', True)),
             'brand_max_sets': int(o.get('brand_max_sets') or 0),
             'brand_cover_first': cover_first,
             'dual_brand_unique': dual_unique,
             'dual_brand_scope': dual_scope,
             'dual_brand_used': [{'scope': k[0], 'brand_key': k[1], 'first_set': v}
                                 for k, v in sorted(dual_brand_used.items(), key=lambda x: str(x[0]))],
             'gift_only': bool(o.get('gift_only')),
             'gift_words': list(o.get('gift_words') or GIFT_WORDS),
             'dual_first_sets': dual_first_sets,
             'dual_first_scope': dual_scope,
             'dual_first': dual_first_meta,
             'note': ('候选品名不够，已按「其次才用重复产品」放宽到复用'
                      if relax_used else
                      ('品名唯一是最高优先级，候选不够时少出套数、不放宽复用'
                       if shortfall else ''))}
    return picked, scope, reuse


# ---------------- 降级放宽阶梯主流程（2026-12-11，函数组入口在枚举完成后 QC 前） ----------------
def run_fallback_ladder(rules, results, picked, name_scope, reuse_meta, by_pid,
                        base, base_all, nogift_pools_fn, groups, strict, cfg,
                        pre_trace, pre_levels):
    """首轮挑选仍有缺口（任一非固定场景块实出 < 配额，含 0 套）时逐级放宽。

    每级只动一类（见 fallback_relax.py 模块说明），动完重新枚举/跨套挑选，
    补齐即停；阶梯走完仍不足则保持缺口并输出诊断（退出码仍走 shortfall）。
    铁律边界不碰：一场景一簇 / 套内不同性质族 / 套内品名唯一 / 单件倍率
    1.2~3.0 / 品牌白名单 / 售罄下架硬过滤 / 用户显式口径（brand_tier、exclude 等）。
    返回 (fb_info, picked, name_scope, reuse_meta)；fb_info.sig_levels 供 gen
    给放宽补出的套打 fallback_levels 标记。
    """
    o = rules['other']
    field = rules['price']['field']
    ladder = cfg['ladder']
    tol = cfg['tolerance']
    trace = [dict(x) for x in pre_trace]
    block_levels = {k: list(v) for k, v in (pre_levels or {}).items()}
    first_sigs = {tuple(sorted(cs['pids'])) for _, cs in picked}

    def got(bi):
        return sum(1 for x in picked if x[0] == bi)

    def short_blocks():
        out = []
        for bi, res in enumerate(results):
            res['_fb_got'] = got(bi)
            if not res['block'].get('fixed') and got(bi) < int(res.get('quota') or 0):
                out.append((bi, res))
        return out

    def resolve(bi):
        """按当前（已放宽的）block 配置重解一个场景块：exclude / 簇闸门 / 软优先
        与首轮求解完全一致，只有阶梯放宽项不同。"""
        blk = results[bi]['block']
        sub = block_rules(rules, blk)
        fallback_relax.fix_mst_floor(blk, sub)
        pool, pool_all = base, base_all
        if blk.get('_fb_gift_downgraded'):
            pool, pool_all = nogift_pools_fn()
            # 礼品装兜底池含未过 gift 一刀切的款（不在 base_all 里），回填 by_pid，
            # 否则 pick_sets 的 content_sig 会 KeyError（L3/L7 放宽套含非礼品装时触发）
            for _r in pool_all:
                by_pid.setdefault(_r['_pid'], _r)
        if blk.get('exclude'):
            pool = [r for r in pool if not any(match_clause(r, x) for x in blk['exclude'])]
            pool_all = [r for r in pool_all
                        if not any(match_clause(r, x) for x in blk['exclude'])]
        gate = resolve_cluster_gate(rules, blk)
        blk['gate'] = gate
        if gate.get('mode') == 'subset':
            keep = set(gate['allowed'])
            pool = [r for r in pool if not r.get('_cluster') or r['_cluster'] in keep]
            pool_all = [r for r in pool_all
                        if not r.get('_cluster') or r['_cluster'] in keep]
        for r in pool:
            r['_pref'] = (not strict) and (r.get('_season_level') == 0)
        res = solve_block(sub, pool, groups, strict, blk, pool_all, gate,
                          fb_pack=fallback_relax.fb_pack_for(blk))
        return res

    for level in ladder:
        shorts = short_blocks()
        if not shorts:
            break
        entries = []
        mutated = False
        if level == 'L1':
            # 0 候选槽位的品类自检已在求解阶段前置处理（pre_trace）；此处只留痕
            done = any(t.get('level') == 'L1' for t in trace)
            entries.append({'level': 'L1', 'scene': '',
                            'action': '已在求解阶段前置处理' if done
                            else '未触发（无 0 候选槽位）',
                            'before': '', 'after': '', 'sets_before': None})
        else:
            for bi, res in shorts:
                blk = res['block']
                name = blk.get('name') or '场景%d' % (bi + 1)
                entry = {'level': level, 'scene': name, 'sets_before': got(bi)}
                applied = False
                if level == 'L2':
                    changed = {}
                    for sl in blk.get('slots') or []:
                        if sl.get('max_price') is not None:
                            changed[str(sl.get('name') or '')] = sl['max_price']
                            sl['max_price'] = None
                    if changed:
                        entry['action'] = '删除槽位单件 max_price 上限（套合计 sum_max 仍封顶）'
                        entry['before'] = changed
                        entry['after'] = {k: None for k in changed}
                        applied = mutated = True
                    else:
                        entry['action'] = '跳过（无槽位 max_price 可删）'
                        entry['before'] = entry['after'] = ''
                elif level == 'L3':
                    applied = fallback_relax.apply_gift_downgrade(rules, blk, entry)
                    mutated = mutated or applied
                elif level == 'L4':
                    applied = fallback_relax.apply_tolerance(blk, tol, entry)
                    mutated = mutated or applied
                elif level == 'L5':
                    # 全局挑选层语义：作用到整份重挑，缺口块触发、整份生效；
                    # scene 仍记缺口块名，便于 trace 归因补出套数
                    applied = fallback_relax.apply_dual_soft(o, entry)
                    if applied:
                        entry['action'] += '（全局挑选层，整份生效）'
                        # 口径同步（2026-12-11）：L5 把 dual_first_sets 降 0 后，必须把
                        # 生效值同步回 rules.selection.top_priority（meta/QC 的数据源），
                        # 否则 QC「前两套全双标签」仍按载入时原口径卡——gen 按降级枚举、
                        # QC 按原口径判的同类分裂（与本轮礼品装逐件检查同构）。
                        try:
                            (rules.setdefault('selection', {})
                                  .setdefault('top_priority', {}))['dual_first_sets'] = \
                                int(o.get('dual_first_sets', 0))
                        except (AttributeError, TypeError, ValueError):
                            pass
                    mutated = mutated or applied
                elif level == 'L6':
                    applied = fallback_relax.apply_name_scope(o, entry)
                    if applied:
                        entry['action'] += '（全局挑选层，整份生效）'
                    mutated = mutated or applied
                elif level == 'L7':
                    # 槽位级收敛截断放宽：候选变化 → 与 L2-L4 同路重枚举
                    applied = fallback_relax.apply_slot_relax(blk, res, entry)
                    mutated = mutated or applied
                if applied and level not in block_levels.setdefault(name, []):
                    block_levels.setdefault(name, []).append(level)
                entries.append(entry)
            if mutated:
                if level in ('L5', 'L6'):
                    # 挑选层语义降级：候选不变，重跑跨套挑选即可
                    picked, name_scope, reuse_meta = pick_sets(results, rules, by_pid)
                else:
                    # 每级重新枚举：只重解仍缺口的块，其余块沿用首轮结果
                    for bi, _res in shorts:
                        results[bi] = resolve(bi)
                    picked, name_scope, reuse_meta = pick_sets(results, rules, by_pid)
                if level == 'L7':
                    # 重枚举完成后回填候选变化（收敛前后款数）：每个非首槽
                    # 放宽后的候选款数与是否仍收敛，供 trace / 说明页披露
                    for e in entries:
                        if e.get('level') != 'L7':
                            continue
                        _bi = next((i for i, _r in enumerate(results)
                                    if (_r['block'].get('name') or '') == e.get('scene')),
                                   None)
                        if _bi is None:
                            continue
                        e['after'] = {str(sl.get('name') or ''): {
                                          'narrowed': bool(sl.get('mark_narrowed')),
                                          'l7_relaxed': bool(sl.get('l7_relaxed')),
                                          'cands': int(sl.get('n_cands') or 0)}
                                      for sl in results[_bi].get('slots') or []}
        for e in entries:
            bi = next((i for i, res in enumerate(results)
                       if (res['block'].get('name') or '') == e.get('scene')), None)
            if bi is not None and e.get('sets_before') is not None:
                e['sets_after'] = got(bi)
                e['sets_gained'] = max(0, e['sets_after'] - e['sets_before'])
            else:
                e['sets_after'] = e['sets_gained'] = None
            trace.append(e)
        for e in entries:
            gain = ('，补出 %d 套' % e['sets_gained']) if e.get('sets_gained') else ''
            print('  [降级放宽 %s] %s：%s（%s → %s）%s'
                  % (e['level'], e.get('scene') or '-',
                     e.get('action') or '-',
                     json.dumps(e.get('before'), ensure_ascii=False, default=str),
                     json.dumps(e.get('after'), ensure_ascii=False, default=str), gain))

    sig_levels = {}
    for bi, cs in picked:
        sig = tuple(sorted(cs['pids']))
        name = results[bi]['block'].get('name') or ''
        lv = block_levels.get(name) or []
        if lv and sig not in first_sigs:
            sig_levels[sig] = list(lv)

    diagnosis = ''
    final_shorts = short_blocks()
    if final_shorts:
        for _bi, res in final_shorts:
            blk = res['block']
            res['_fb_reach'] = '[%.1f, %.1f]' % (res.get('lo') or 0, res.get('hi') or 0)
            _bp = blk.get('price') or {}
            res['_fb_budget'] = '[%s, %s]' % (_bp.get('sum_min'), _bp.get('sum_max'))
        diagnosis = fallback_relax.diagnose(results, final_shorts, ladder, block_levels)

    # L3 生效口径落盘（2026-12-11）：把每个 L3 触发块的枚举层硬校验参数
    # （fb_pack：min_gift + gift_slots 配置序）按场景名汇总，经 fb_meta 写进
    # combos.meta.fallback_relax.gift_pack——QC 礼品装检查从同一份生效配置推导，
    # 单一数据源，不再出现「gen 按降级枚举、QC 按每件礼盒原口径卡」的分裂。
    # slot 形态（装型模式）同样落盘：QC 无论 gift_on/pack_active 与否都能按
    # 同一套 min_gift/gift_slots 复算。未触发 L3 时为空 dict，QC 行为不变。
    gift_pack = {}
    for res in results:
        blk = res['block']
        if not blk.get('_fb_gift_downgraded'):
            continue
        fp = fallback_relax.fb_pack_for(blk)
        if not fp:
            continue
        _slots = blk.get('slots') or []
        _gs = [int(x) for x in (fp.get('gift_slots') or [])]
        gift_pack[str(blk.get('name') or '')] = {
            'min_gift': int(fp.get('min_gift') or 1),
            'gift_slots': _gs,
            'slot_names': [str(_slots[j].get('name') or '')
                           for j in _gs if 0 <= j < len(_slots)]}

    return {'enabled': True, 'ladder': ladder, 'tolerance': tol,
            'triggered': bool(block_levels),
            'trace': trace,
            'levels': {k: list(v) for k, v in block_levels.items()},
            'sig_levels': sig_levels, 'diagnosis': diagnosis,
            'gift_pack': gift_pack,
            }, picked, name_scope, reuse_meta


def gen(rules, rows):
    global _FULL_ACTIVE_POOL
    _FULL_ACTIVE_POOL = rows  # 全活跃池（尚未过礼品装/场景簇/exclude），供死条件诊断按"价册全池"口径统计
    # 品类槽位条件防呆（固定口径 39，2026-12-10）：在 gen 入口、全活跃池上归一化一次，
    # 覆盖 load_rules 后已 merge 进 rules 的三份固定套资产。改写只影响 clause 文本
    # （本来 0 命中的死条件救活），不改任何硬门槛。报告进 meta 供 QC ⑲ 复算比对。
    rules, _slot_report = slot_cond.normalize_rules(rules, rows)
    if _slot_report.get('n_changed'):
        print('  [品类条件防呆] 归一化 %d 条品类 clause（纠正 %d 条、剩余死条件 %d 条、'
              '偏窄提示 %d 条）'
              % (_slot_report['total_clauses'], _slot_report['n_changed'],
                 _slot_report['n_dead'], len(_slot_report['narrow'])))
    p, o = rules['price'], rules['other']
    field = p['field']
    # 降级放宽（2026-12-11，默认开）：CLI 覆盖已在 main 落盘进 rules.other
    fb_cfg = fallback_relax.config(o)
    fb_pre_trace, fb_pre_levels = [], {}
    # 档期品牌优先（用户 2026-12-08，默认已开）：12-01~02-28 组合方案在符合需求前提下
    # 优先出包含指定品牌/指定产品的方案。软优先：只加分不锁死，硬约束永远在前。
    n_dp = tag_date_prefer(rows, rules)
    dp = rules.get('date_prefer') or {}
    if dp.get('active'):
        print('  档期品牌优先（%s ~ %s）：池内命中 %d 件（%s）；组合打分加分 %.2f×命中件占比，'
              '只加分不锁死，符合需求（硬约束/用户点名规则）永远在前'
              % (dp['window'].get('start'), dp['window'].get('end'), n_dp,
                 '/'.join(list(dp.get('brands') or [])
                          + [str(pr.get('label') or pr.get('brand') or '')
                             for pr in (dp.get('prefer_products') or [])]),
                 float(dp.get('weight') or 0.12)))
    base = build_candidates(rows, rules)
    # 固定口径 47：装型模式在本作用域也要可见（meta.selection.pack_type 披露用）
    pack_active = pack_type_active(rules)
    print(f'可用产品池: {len(base)} / {len(rows)}（字段={field}）')
    # 白名单兜底池：品类里只有白牌时（海水产品/食用菌/巧克力…）不至于把任务打成 0 套，用到了会披露
    base_all = (build_candidates(rows, rules, brand_filter=False)
                if (o.get('brand_allow') or []) else base)
    # 兜底池也要打标记：它比 base 多出的那批若没 _mark_level，取默认值 1 会把
    # 「备注=独家定制」的行报成不一致（QC 逐件核对备注，会直接判失败）
    if base_all is not base:
        annotate_marks(base_all, rules)
    # 2026-12-12 品类品牌索引（默认开）：基于目录全局池给每行打品牌级分层软排序字段。
    # 必须在场景过滤/槽位收敛之前基于 base（全局池）算，保证品牌层级是目录稳定属性。
    bi_stat = annotate_brand_index(base, rules)
    if base_all is not base:
        annotate_brand_index(base_all, rules)
    if bi_stat.get('enabled'):
        n0 = sum(d.get('T0', 0) for d in bi_stat['by_cat'].values())
        n1 = sum(d.get('T1', 0) for d in bi_stat['by_cat'].values())
        print('  品类品牌索引：默认打开——独家品牌 %d 款 / 入仓品牌 %d 款（按品类内聚合，'
              '同档内先于目录行序取货；四档收敛与双标签内知名度不变）' % (n0, n1))
    # 场景簇（用户 2026-11-24，优先级最高）：一个方案只服务一个场景。
    # 给池内每行写 _cluster，按性质族归簇（米面粮油=staple / 坚果糕点肉休食饮料=snack …）
    cl_cfg = scene_cluster.load()
    cl_stat = scene_cluster.annotate(base, cl_cfg)
    if base_all is not base:
        scene_cluster.annotate(base_all, cl_cfg)
    if cl_cfg.get('enabled', True):
        top = '、'.join('%s %d' % (scene_cluster.label_of(k, cl_cfg), v)
                        for k, v in sorted(cl_stat['by_cluster'].items(), key=lambda x: -x[1]))
        print('  场景簇口径：一个方案只服务一个场景（米面粮油 vs 坚果糕点肉休食饮料 不混套）｜'
              f'池内 {cl_stat["total"]} 款：{top or "无"}'
              + ('｜未判定 %d 款（不参与簇约束）' % cl_stat['unjudged'] if cl_stat['unjudged'] else ''))
    else:
        print('  [warn] 场景簇已关闭（category.unique_scene=false）：本次允许一套混多个场景')
    # 性质族去重口径（用户 2026-11-22，2026-11-25 升为最高优先级）：同一个方案里不放同性质的产品
    if rules['category'].get('unique_nature', True):
        nat_txt, _ = nature_map.summary(base)
        print('  性质族去重【最高优先级】：同一方案内不放同性质产品（按【品名】判，品名代表的'
              '大类也算；没有放宽通道，违反整套作废）｜' + nat_txt)
    else:
        print('  [warn] unique_nature 已关闭：本次只保留旧的「同大类不重复」判定')

    # 全局选品口径摘要（用户 2026-11-22）：单件倍率 / 可识别品牌 / 定制入仓优先
    sel = rules.get('selection') or {}
    if sel.get('item_ratio_min') or sel.get('item_ratio_max'):
        print('  单件倍率口径 %s~%s（市场价÷代发价，硬门槛）'
              % ('-' if sel.get('item_ratio_min') is None else '%.2f' % sel['item_ratio_min'],
                 '-' if sel.get('item_ratio_max') is None else '%.2f' % sel['item_ratio_max']))
    elif not item_ratio_enabled(p):
        print('  单件倍率口径：已停用（selection.json item_ratio.enabled=false，目录筛选口径），'
              '仅计算展示不做剔除；rules.price 写 item_ratio_min/max 可单任务恢复')
    n_marked = annotate_marks(base, rules)
    if o.get('mark_prefer'):
        mc = mark_counts(base)
        if len(o.get('mark_tiers') or []) >= 4:
            print('  选品四档优先：【独家】+【入仓】%d 件 → 仅【独家】%d 件 → 知名品牌 %d 件'
                  ' → 其他合适搭配 %d 件（共 %d 件；不够件数才逐档补齐）'
                  % (mc.get(0, 0), mc.get(1, 0), mc.get(2, 0), mc.get(3, 0), len(base)))
        elif len(o.get('mark_tiers') or []) >= 3:
            print('  选品三层优先：【%s】%d 件 → 知名品牌 %d 件 → 其他产品 %d 件'
                  '（先只用标记款，不够件数用知名品牌补齐，再不够才退到其他；共 %d 件）'
                  % ('】【'.join(o['mark_prefer']), mc.get(0, 0), mc.get(1, 0), mc.get(2, 0), len(base)))
        else:
            print('  【%s】优先：池内带标记 %d / %d 件，槽位有标记货就先只用标记货，'
                  '凑不出才用其他产品填充' % ('】【'.join(o['mark_prefer']), n_marked, len(base)))
        print('  同档位四档优先：挑选顺序按「独家+入仓 → 仅独家 → 知名品牌 → 其他」逐档比较，'
              '同档比评分；品名唯一不放宽（候选不够宁可少出套数）｜双标签权重 %.2f｜品名复用兜底 %s'
              % (float(o.get('mark_weight') or 0),
                 '关闭' if o.get('name_unique_hard', True) else '开启'))
        if int(o.get('dual_first_sets', 2)) > 0:
            print('  前两套全双标签【硬约束】：同一档位/Sheet前 %d 套非固定方案必须全部为'
                  '【独家】+【入仓】，第 %d 套起才允许其他四档产品；固定套豁免，候选不够少出套数'
                  % (int(o['dual_first_sets']), int(o['dual_first_sets']) + 1))
    if o.get('brand_tier_group'):
        print('  同等级品牌组合【本次新口径】：一套内品牌优先同一知名度等级；'
              '该级凑不出按 %s → 自由搭配 逐级回退（固定套锚点不参与）'
              % '→'.join(str(x).upper() for x in (o.get('brand_tier_order') or ['S', 'A', 'B'])))
    lp = o.get('link_policy') or {}
    print('  选品不看链接：礼品渠道口径（不要求链接、不核京东/淘宝有货）'
          if not lp.get('require') else
          '  [warn] 本次按 rules 要求筛链接（other.require_link=true），非常规口径')

    sea = rules.get('seasonal') or {}
    groups = active_groups(rules)
    strict = bool(groups) and sea.get('mode', 'score') == 'strict'
    if groups:
        print(f'  限定优先「{sea.get("name", "季节限定")}」生效：{sea.get("reason")}'
              f'（今天 {sea.get("today")}，模式 {sea.get("mode")}）')
        annotate_season(base, groups)
        if not strict:   # 加分模式：首选层进 _pref，靠打分排前面
            for r in base:
                r['_pref'] = r['_season_level'] == 0
        hit = {}
        for r in base:
            if r['_season_level'] == 0:
                hit[r['_season_group']] = hit.get(r['_season_group'], 0) + 1
        print('  首选层可用款数（全池）: ' + '；'.join(f'{k or "未分组"} {v}' for k, v in hit.items() or [('无', 0)]))
        if strict:
            ms = num(sea.get('min_share'))
            ms = 0.5 if ms is None else ms
            print(f'  触发口径：槽位内该品类占比 ≥ {ms:.0%} 才强制首选款，'
                  f'品类没出现或只是零星混在别的品类里 → 不干预')
    else:
        print(f'  限定优先未生效：{sea.get("reason", "未配置")}')

    # 降级放宽 L3 兜底池（惰性构建一次）：未过全局礼品装一刀切的候选，
    # 其余硬门槛（倍率/白名单/售罄/排除）照旧——供「每套至少 1 件礼盒」降级后枚举用
    _nogift_cache = []
    def _nogift_pools():
        if _nogift_cache:
            return _nogift_cache[0]
        r2 = {**rules, 'other': {**rules['other'], 'gift_only': False}}
        b_ng = build_candidates(rows, r2)
        scene_cluster.annotate(b_ng, cl_cfg)
        annotate_marks(b_ng, rules)
        if groups:
            annotate_season(b_ng, groups)
        b_all_ng = (build_candidates(rows, r2, brand_filter=False)
                    if (o.get('brand_allow') or []) else b_ng)
        if b_all_ng is not b_ng:
            annotate_marks(b_all_ng, rules)
            scene_cluster.annotate(b_all_ng, cl_cfg)
        _nogift_cache.append((b_ng, b_all_ng))
        print('  [降级放宽] 礼品装兜底池：%d 款（未过全局 gift_only 一刀切，'
              '倍率/白名单/售罄过滤照旧）' % len(b_ng))
        return _nogift_cache[0]

    blocks = scenario_blocks(rules)
    # 常驻固定套（上海品牌套）：不看任务主题，每次生成方案都追加，排在最前面先占配额
    always_items = []
    ablocks, a_skips, always_on, always_reason = always_fixed_blocks(rules, base)
    n_always_cfg = len((rules.get('fixed_always') or {}).get('sets') or [])
    if n_always_cfg and always_on:
        print('  常驻固定套：启用（%s）；配置 %d 条，可执行 %d 条'
              % (always_reason, n_always_cfg, len(ablocks)))
        if ablocks:
            print('    本版常驻套：' + '；'.join('%s %s' % (b['fixed_id'], b['name'])
                                             for b in ablocks))
        blocks = ablocks + blocks
    elif n_always_cfg:
        print('  常驻固定套：未追加（%s）' % always_reason)
    pre_n = len(ablocks) if (n_always_cfg and always_on) else 0
    for s in a_skips:
        always_items.append({'id': s['id'], 'name': s['name'], 'status': 'skipped',
                             'kind': s.get('kind') or 'config', 'reason': s.get('reason') or '',
                             'sets': 0, 'anchor_role': s.get('anchor_role') or '',
                             'anchor_match': s.get('anchor_match') or [],
                             'anchor_exclude': s.get('anchor_exclude') or [],
                             'tier': s.get('tier') or '',
                             'price_follow': s.get('price_follow'),
                             'price_range': s.get('price_range') or []})

    # 品牌锚点固定套（2026-12-01）：上海专题出紫燕，其余任务出科尔沁+袋鼠先生。
    # 与春节固定套/上海套独立，不顶替周黑鸭 F01；插在预置套之后、主场景之前。
    brand_items = []
    bblocks, b_skips, brand_on, brand_reason = brand_fixed_blocks(rules, base)
    n_brand_cfg = len((rules.get('fixed_brand') or {}).get('selected') or [])
    if n_brand_cfg:
        if brand_on:
            print('  品牌锚点固定套：启用（%s）；可执行 %d 条' % (brand_reason, len(bblocks)))
            if bblocks:
                print('    本版品牌锚点套：' + '；'.join('%s %s' % (b['fixed_id'], b['name'])
                                                    for b in bblocks))
            blocks = blocks[:pre_n] + bblocks + blocks[pre_n:]
            pre_n += len(bblocks)
        else:
            print('  品牌锚点固定套：未追加（%s）' % brand_reason)
    for s in b_skips:
        brand_items.append({'id': s['id'], 'name': s['name'], 'status': 'skipped',
                            'kind': s.get('kind') or 'config', 'reason': s.get('reason') or '',
                            'sets': 0, 'anchor_role': s.get('anchor_role') or '',
                            'anchor_match': s.get('anchor_match') or [],
                            'anchor_exclude': s.get('anchor_exclude') or [],
                            'tier': s.get('tier') or '',
                            'price_follow': s.get('price_follow'),
                            'price_range': s.get('price_range') or []})

    # 场景化锚点套（2026-12-11）：主品周黑鸭/袋鼠先生/特诺娜，配品随场景槽位，
    # 只在亲和场景匹配时出1套。默认关，rules.other.anchor_scene_sets=true 才启用。
    anchor_scene_items = []
    asblocks, as_skips, as_on, as_reason = anchor_scene_blocks(rules, base)
    if as_on and asblocks:
        print('  场景化锚点套：启用（%s）；可执行 %d 条' % (as_reason, len(asblocks)))
        print('    本版场景锚点套：' + '；'.join('%s %s→%s' % (b['fixed_id'], b['name'], b.get('tier'))
                                          for b in asblocks))
        blocks = blocks[:pre_n] + asblocks + blocks[pre_n:]
        pre_n += len(asblocks)
    elif as_on:
        print('  场景化锚点套：未出套（%s）' % as_reason)
    for s in as_skips:
        anchor_scene_items.append({'id': s['id'], 'name': s['name'], 'status': 'skipped',
                            'kind': s.get('kind') or 'config', 'reason': s.get('reason') or '',
                            'sets': 0, 'anchor_role': s.get('anchor_role') or '',
                            'anchor_match': s.get('anchor_match') or [],
                            'tier': s.get('tier') or '',
                            'price_follow': s.get('price_follow'),
                            'price_range': s.get('price_range') or []})

    # 春节固定套：只在春节/年货主题任务里追加，独立成场景、排在主场景前面先占配额（2026-11-22）
    fixed_on, fixed_reason = fixed_sets_wanted(rules)
    fixed_skips, fixed_items = [], []
    n_fixed_cfg = len(sea.get('fixed_sets') or [])
    if n_fixed_cfg:
        if fixed_on:
            fblocks, fixed_skips = fixed_blocks(rules, base)
            print(f'  春节固定套：启用（{fixed_reason}）；配置 {n_fixed_cfg} 条，可执行 {len(fblocks)} 条')
            if fblocks:
                print('    本版固定套：' + '；'.join('%s %s' % (b['fixed_id'], b['name'])
                                                 for b in fblocks))
            blocks = blocks[:pre_n] + fblocks + blocks[pre_n:]
        else:
            print(f'  春节固定套：未追加（{fixed_reason}）')
    for s in fixed_skips:
        fixed_items.append({'id': s['id'], 'name': s['name'], 'status': 'skipped',
                            'kind': s.get('kind') or 'config', 'reason': s.get('reason') or '',
                            'sets': 0, 'anchor_role': s.get('anchor_role') or '',
                            'anchor_match': s.get('anchor_match') or [],
                            'anchor_exclude': s.get('anchor_exclude') or [],
                            'tier': s.get('tier') or '',
                            'price_follow': s.get('price_follow'),
                            'price_range': s.get('price_range') or []})

    # 固定套预算跟随档位（2026-12-09）+ 并入档位表（2026-12-10 优化1）：两件事分开披露。
    # 预算跟随 = fixed_sets_price_follow；并入工作表 = fixed_sets_merge_tier（仅 legacy 生效）。
    _fpf_on = bool(o.get('fixed_sets_price_follow', True))
    _fpf_tiers = tier_follow_scenarios(rules) if _fpf_on else []
    _merge_on = bool(o.get('fixed_sets_merge_tier', True))
    _legacy_tiers = [t['tier'] for t in tier_follow_scenarios(rules)]
    # 逐套归属：从已展开的固定套 block 的 price_follow 汇总（follow 每档一套 / legacy 每 id 一套）
    _assign = []
    for _b in blocks:
        _pf = _b.get('price_follow') or {}
        if _b.get('fixed') and _pf:
            _assign.append({'id': _b.get('fixed_id'), 'name': _b.get('name'),
                            'tier': _pf.get('tier') or _b.get('tier'),
                            'enabled': bool(_pf.get('enabled')),
                            'merge': bool(_pf.get('merge')),
                            'basis': _pf.get('basis') or '',
                            'json_price': _pf.get('json_price') or []})
    follow_meta = {'enabled': _fpf_on,
                   'mode': 'follow' if _fpf_tiers else 'legacy',
                   'tiers': [t['tier'] for t in _fpf_tiers],
                   'merge_tier': _merge_on,
                   'sheet_map': o.get('fixed_sets_sheet_map') or {},
                   'assignment': _assign,
                   'reason': ('' if _fpf_tiers else
                              ('other.fixed_sets_price_follow=false：预算按 assets json 原配置价'
                               '（不跟随档位）；' if not _fpf_on else
                               'rules 里没有「有 tier 且带预算」的场景档位：预算按 assets json'
                               ' 原配置价（不跟随档位）；')
                              + ('并入工作表按 fixed_sets_merge_tier（条目 tier/sheet_map/'
                                 '档位标签数值距离）派生' if _merge_on else
                                 'fixed_sets_merge_tier=false：固定套落独立「固定套」档'))}
    # V7（2026-12-09 主理人拍板）：逐档位增记继承标记（哪些档位继承了
    # market_sum_min / 独家槽），只加键不改 tiers 结构
    _inherit = []
    for t in _fpf_tiers:
        if t.get('market_sum_min') is not None or t.get('exclusive_slots'):
            _inherit.append({'tier': t['tier'],
                             'market_sum_min': t.get('market_sum_min'),
                             'exclusive_slots': [
                                 {'name': s.get('name') or '', 'count': s.get('count'),
                                  'match': s.get('match') or [], 'any': s.get('any') or []}
                                 for s in (t.get('exclusive_slots') or [])]})
    if _inherit:
        follow_meta['inherit'] = _inherit
        print('  固定套继承档位硬条件：%s'
              % '；'.join('%s←%s%s' % (x['tier'],
                                       ('market_sum_min≥%s' % x['market_sum_min'])
                                       if x['market_sum_min'] is not None else '',
                                       ('、独家槽×%d' % sum(s.get('count') or 1
                                                        for s in x['exclusive_slots']))
                                       if x['exclusive_slots'] else '')
                         for x in _inherit))
    if _fpf_tiers:
        print('  固定套预算跟随档位【预算】：开启——每个档位（%s）各展开一组固定套，'
              '预算跟随档位区间、并入对应档位工作表；锚点硬要求与 Σ市场价门槛不豁免'
              % '/'.join(t['tier'] for t in _fpf_tiers))
        print('  固定套并入档位表【工作表归属】：跟随模式下同预算一并并入（不受 '
              'fixed_sets_merge_tier 影响）')
    else:
        # legacy：预算跟随与工作表归属解耦，分别说清
        print('  固定套预算跟随档位【预算】：未生效——预算按 assets json 原配置价，不跟随档位')
        if _merge_on:
            _assign_txt = '；'.join('%s→%s档(%s)' % (a['id'], a['tier'], a['basis'])
                                    for a in _assign if a.get('tier')) or '（本版无可执行固定套）'
            print('  固定套并入档位表【工作表归属】：开启（fixed_sets_merge_tier=true，'
                  '预算仍按原配置价）——%s' % _assign_txt)
        else:
            print('  固定套并入档位表【工作表归属】：关闭（fixed_sets_merge_tier=false）——'
                  '固定套落独立「固定套」档，预算按原配置价')

    # 场景模式只看「用户自己配的场景」，固定套插队不算多场景
    core_blocks = [b for b in blocks if not b.get('fixed')] or blocks
    mode = ('multi' if len(core_blocks) > 1
            else ('single' if core_blocks[0].get('explicit') else 'none'))
    mode_txt = {'multi': f'多场景（{len(blocks)} 个场景各出方案）',
                'single': '单场景（一套槽位结构，多套方案）',
                'none': '未配场景（沿用 category.slots 的单一结构）'}[mode]
    print(f'  场景模式：{mode_txt}')

    results, fixed_err = [], {}
    cluster_skips = []
    for blk in blocks:
        sub = block_rules(rules, blk)
        pool, pool_all = base, base_all
        if blk['exclude']:
            pool = [r for r in base if not any(match_clause(r, x) for x in blk['exclude'])]
            pool_all = [r for r in base_all
                        if not any(match_clause(r, x) for x in blk['exclude'])]
        # 场景簇闸门（用户 2026-11-24，最高优先级）：先把不属于本场景的品类从候选池剔掉，
        # 再枚举——留到叶层再判会白白枚举一堆注定作废的组合。
        gate = resolve_cluster_gate(rules, blk)
        blk['gate'] = gate
        if gate['mode'] == 'subset':
            keep = set(gate['allowed'])
            pool = [r for r in pool if not r.get('_cluster') or r['_cluster'] in keep]
            pool_all = [r for r in pool_all
                        if not r.get('_cluster') or r['_cluster'] in keep]
        # 每个场景重算软优先标记，避免上一个场景的 _pref 泄漏过来
        for r in pool:
            r['_pref'] = (not strict) and (r.get('_season_level') == 0)
        try:
            res = solve_block(sub, pool, groups, strict, blk, pool_all, gate)
        except SystemExit as e:
            why = str(e.code or '求解失败')
            # 固定套不能因为某个槽位没货就把整单打断：记下原因、跳过该套，交给 QC 与说明页披露
            if blk.get('fixed'):
                fixed_err[blk['fixed_id']] = {'kind': 'slot_empty', 'reason': why}
                print(f'  [固定套] {blk["fixed_id"]} {blk["name"]} 求解失败并跳过：{why}')
                continue
            # 场景簇把某槽位清空（该场景里本来就没有这个品类）→ 跳过该场景并点名，
            # 不硬塞别的场景的货，也不因为一个场景跑不通就废掉整单
            if gate['mode'] == 'subset':
                cluster_skips.append({'name': blk['name'], 'allowed': list(gate['allowed']),
                                      'source': gate['source'], 'reason': why})
                print(f'  [warn] 场景「{blk["name"]}」在场景簇「'
                      f'{"＋".join(scene_cluster.label_of(k) for k in gate["allowed"])}」内无候选，'
                      f'本场景跳过（{why}）；不拿别的场景的品类硬凑')
                continue
            # 降级放宽（2026-12-11，默认开）：核心场景块求解失败时先做前置自检再决定放弃——
            # 槽位 0 候选 → L1 品类覆盖自检（扫同场景簇内能命中的相邻大类/品名词扩进 any）；
            # 槽位凑不出件数组合 → L2 删槽位单件 max_price。各重试一次，仍失败按原行为抛出。
            fb_rescued = False
            if fb_cfg.get('enabled'):
                if '无候选' in why:
                    added = fallback_relax.expand_slots(blk['slots'], pool, field, rules)
                    if added:
                        for _a in added:
                            print('  [降级放宽 L1] 场景「%s」槽位「%s」0 候选，扩进品类条件：%s'
                                  '（扩后命中 %d 款）'
                                  % (blk.get('name'), _a['slot'], '、'.join(_a['added']),
                                     _a['after']))
                        fb_pre_trace.append(
                            {'level': 'L1', 'scene': blk.get('name') or '',
                             'action': '品类覆盖自检：0 候选槽位扩进相邻大类/品名词 any',
                             'before': {a['slot']: 0 for a in added},
                             'after': {a['slot']: a['after'] for a in added},
                             'added': {a['slot']: a['added'] for a in added},
                             'sets_before': 0})
                        fb_pre_levels.setdefault(blk.get('name') or '', []).append('L1')
                        fb_rescued = True
                elif '凑不出件数组合' in why:
                    changed = {}
                    for sl in blk.get('slots') or []:
                        if sl.get('max_price') is not None:
                            changed[str(sl.get('name') or '')] = sl['max_price']
                            sl['max_price'] = None
                    if changed:
                        print('  [降级放宽 L2] 场景「%s」删槽位单件 max_price：%s'
                              '（套合计 sum_max 仍封顶）' % (blk.get('name'), changed))
                        fb_pre_trace.append(
                            {'level': 'L2', 'scene': blk.get('name') or '',
                             'action': '删槽位单件 max_price 上限（套合计 sum_max 仍封顶）',
                             'before': changed, 'after': {k: None for k in changed},
                             'sets_before': 0})
                        fb_pre_levels.setdefault(blk.get('name') or '', []).append('L2')
                        fb_rescued = True
            if fb_rescued:
                res = solve_block(sub, pool, groups, strict, blk, pool_all, gate)
            else:
                raise
        # ===== 2026-12-12 实测驱动动态件数（守门裁定，口径10；取代「价格上界达标」口径）=====
        # 位置：solve_block 之后、L1-L5 放宽阶梯之前。扩件是加严方向（多一件），不与放宽混同。
        # 件数不靠上界反推：基础 slots 实测有套就用基础；实测 0 套才深拷贝扩件重跑完整
        # solve_block（enumerate+evaluate 的硬门槛全部生效，严禁自己拼 result 绕过）；
        # actual_counts 一律按实测采用的 slots 回填，禁手填。
        _pf_dyn = (blk.get('price_follow') or {})
        if blk.get('fixed') and _pf_dyn.get('count_mode') == 'dynamic':
            _n_base = sum(max(1, int(s.get('count', 1))) for s in blk['slots'])
            _base_found = len(res.get('found') or [])
            if _base_found:
                # 基础件实测出套 → 采用基础件数，不扩；actual_counts 按实测采用 slots 回填
                _pf_dyn['actual_counts'] = [max(1, int(s.get('count', 1)))
                                            for s in blk['slots']]
                _pf_dyn['expanded'] = None
                (_pf_dyn.get('expand_plan') or {})['adopted_variant'] = -1
                print('  [固定套件数] %s %s 基础%d件实测出%d套 → 不扩件'
                      % (blk['fixed_id'], blk.get('tier'), _n_base, _base_found))
            elif not blk.get('expand_slots_list'):
                fixed_err[blk['fixed_id']] = {
                    'kind': 'no_combo',
                    'reason': '基础%d件实测0套且未声明可扩槽（无 expand_slots_list），跳过' % _n_base}
                print('  [固定套件数] %s %s 基础%d件实测0套、无可扩槽 → 跳过'
                      % (blk['fixed_id'], blk.get('tier'), _n_base))
            else:
                # 基础实测 0 套 → 按「能出套就停」逐级扩件，每级都深拷贝 blk 重跑完整 solve_block
                _plan = _pf_dyn.get('expand_plan') or {}
                _variants = list(blk.get('expand_slots_list') or [])
                _plan_variants = list(_plan.get('variants') or [])
                if _plan_variants and all(v.get('static_impossible') for v in _plan_variants):
                    _d = _plan_variants[-1]['static_impossible']
                    fixed_err[blk['fixed_id']] = {
                        'kind': _d.get('kind') or 'budget',
                        'reason': ('基础%d件实测0套；各级扩件静态均确定无解（末级%s：lo=%s/hi=%s、'
                                   'mkt_hi=%s vs floor=%s），不硬塞'
                                   % (_n_base, _d.get('kind'), _d.get('lo'),
                                      _d.get('hi'), _d.get('mkt_hi'), _d.get('floor')))}
                    print('  [固定套件数] %s %s 基础%d件实测0套、扩件静态全灭(%s) → 跳过'
                          % (blk['fixed_id'], blk.get('tier'), _n_base, _d.get('kind')))
                else:
                    _adopted = False
                    for _i, _slots_v in enumerate(_variants):
                        if _i < len(_plan_variants) and _plan_variants[_i].get('static_impossible'):
                            continue  # 该级静态确定无解，直接试下一级
                        _n_v = sum(max(1, int(s.get('count', 1))) for s in _slots_v)
                        _label = (_plan_variants[_i].get('label') if _i < len(_plan_variants)
                                  else '扩件第%d级' % (_i + 1))
                        _exp_blk = copy.deepcopy(blk)
                        _exp_blk['slots'] = copy.deepcopy(_slots_v)
                        _sub_exp = block_rules(rules, _exp_blk)
                        try:
                            _res_exp = solve_block(_sub_exp, pool, groups, strict,
                                                   _exp_blk, pool_all, gate)
                        except SystemExit:
                            _res_exp = None
                        _exp_found = len(_res_exp.get('found') or []) if _res_exp else 0
                        if not _exp_found:
                            continue
                        # 本级出套 → 覆盖 res 的结果字段（保留 res['block'] 原身份供 meta 匹配）
                        for _k in ('found', 'stats', 'slots', 'season_info', 'mark',
                                   'sea_mode', 'price', 'low', 'lo', 'hi'):
                            res[_k] = _res_exp[_k]
                        blk['slots'] = _exp_blk['slots']  # meta/说明页反映实际采用件数
                        _pf_dyn['actual_counts'] = [max(1, int(s.get('count', 1)))
                                                    for s in blk['slots']]
                        _pf_dyn['expanded'] = {
                            'tier': blk.get('tier') or '', 'from': _n_base, 'to': _n_v,
                            'found': _exp_found, 'label': _label,
                            'reason': ('基础%d件枚举0套，%s（%d件）后实测出%d套，采用该件数'
                                       '（实测驱动，非价格上界判定）'
                                       % (_n_base, _label, _n_v, _exp_found)),
                            'floor': _plan.get('floor'),
                            'base_mkt_hi': _plan.get('base_mkt_hi'),
                        }
                        print('  [固定套件数] %s %s 基础%d件实测0套 → %s（%d件）实测出%d套，采用'
                              % (blk['fixed_id'], blk.get('tier'), _n_base,
                                 _label, _n_v, _exp_found))
                        (_pf_dyn.get('expand_plan') or {})['adopted_variant'] = _i
                        _adopted = True
                        break
                    if not _adopted:
                        fixed_err[blk['fixed_id']] = {
                            'kind': 'no_combo',
                            'reason': ('基础%d件与各级扩件实测均0套（枚举被硬门槛卡住，'
                                       '不兜底、不硬塞）' % _n_base)}
                        print('  [固定套件数] %s %s 基础%d件与各级扩件实测均0套 → 跳过'
                              % (blk['fixed_id'], blk.get('tier'), _n_base))
        results.append(res)

    if not results:
        why = ('；'.join('%s（%s）' % (x['name'], x['reason']) for x in cluster_skips)
               or '见上文 [warn]')
        raise SystemExit(
            '没有任何场景产出方案：%s。若上面有「在场景簇…内无候选」的提示，说明该场景的槽位里放了'
            '不属于这个场景的品类（如「年货待客」里放了大米/食用油）——把槽位换成该场景的品类，'
            '或按真实需要补 clusters 并在交付表披露；不许写 clusters: ["*"] 或 --no-scene-cluster 蒙过去。'
            % why)

    # 全品牌兜底池是 base 的超集，用它建索引，否则兜底选中的单品在 by_pid 里查不到
    by_pid = {r['_pid']: r for r in base_all}
    picked, name_scope, reuse_meta = pick_sets(results, rules, by_pid)
    if reuse_meta['relax_level']:
        print('  [warn] 候选品名/品牌不够，已放宽到复用：重复品名 %d 个、重复单品 %d 个（说明页会披露）'
              % (len(reuse_meta['name_dups']), len(reuse_meta['item_dups'])))
    empty = [res['block']['name'] for i, res in enumerate(results)
             if not any(bi == i for bi, _ in picked)]
    if empty:
        print('  [warn] 以下场景本版没出方案：%s（候选组合不足或被去重卡住，'
              '见各场景「过门槛」个数；必要时放宽该场景预算或降 ratio_min）' % '、'.join(empty))

    # 降级放宽阶梯主流程（2026-12-11）：首轮挑选仍有缺口时逐级放宽、每级重新枚举，
    # 补齐即停；关闭（fallback_relax=false / --no-fallback-relax）时整段跳过、行为不变
    fb_meta = None
    fb_sig_levels = {}
    if fb_cfg.get('enabled'):
        fb_info, picked, name_scope, reuse_meta = run_fallback_ladder(
            rules, results, picked, name_scope, reuse_meta, by_pid,
            base, base_all, _nogift_pools, groups, strict, fb_cfg,
            fb_pre_trace, fb_pre_levels)
        fb_sig_levels = fb_info.get('sig_levels') or {}
        fb_meta = {k: v for k, v in fb_info.items() if k != 'sig_levels'}
        fb_meta['marked_sets'] = []

    sets, season_info = [], []
    for res in results:
        for i in res['season_info']:
            merge_season_info(season_info, i)

    # 固定口径 64②：主品动态选择时记录已被占用的主品品牌，跨全集去重（同一档位内主品品牌唯一）。
    _dyn_main_brands = set()

    for bi, cset in picked:
        res = results[bi]
        blk, sp = res['block'], res['price']
        enforced_by_slot = {s['name']: (s.get('enforced') or set()) for s in res['slots']}
        best_by_slot = {s['name']: (s.get('best') or {}) for s in res['slots']}
        # 主品唯一模式（口径52）：标出每套主品 pid（配置首槽 _fb_orig_idx==0），
        # 供 QC 在 main_item_unique_only 下只校验主品跨套唯一、副品放行复用。
        _main_pid = None
        # 固定口径 64②（用户 2026-12-13）：主品动态分支——不再固定绑定某个槽，
        #   而是从【该套已选中的品】里按资质（独家tag>双标签>评级>价）选一件当主品，
        #   并跨套主品品牌去重，使一个场景里主品可来自不同品类/品牌（大米/调味/杂粮/油皆可）。
        #   资质相同时按枚举原序，保证确定性。
        #   例外：固定套（block.fixed）不吃动态分支——固定套的语义就是「锚点品牌打头」
        #   （如 F02 特诺娜油礼套），主品必须落在锚点槽，否则场景名与方案自相矛盾。
        _blk_fixed = bool((blk or {}).get('fixed'))
        if o.get('main_pid_exclusive') and cset.get('main_pid'):
            # 固定口径 65：主品由 pick_sets 统一裁定并写进 cset，输出层直接沿用，
            #   保证「枚举时登记的主品」=「表里标★的主品」，不会两处各算一次。
            _main_pid = cset['main_pid']
            if _main_pid:
                _dyn_main_brands.add(by_pid[_main_pid].get('品牌'))
        elif o.get('main_dynamic_pick') and not _blk_fixed:
            _cand = sorted(range(len(cset['pids'])),
                           key=lambda i: (_main_quality_score(by_pid[cset['pids'][i]], o, field), i))
            _chosen = None
            for _i in _cand:
                _b = by_pid[cset['pids'][_i]].get('品牌')
                if _b not in _dyn_main_brands:
                    _chosen = _i
                    break
            if _chosen is None and _cand:
                _chosen = _cand[0]   # 全品牌都被占用：退回资质最优（QC 会披露）
            if _chosen is not None:
                _main_pid = cset['pids'][_chosen]
                _dyn_main_brands.add(by_pid[_main_pid].get('品牌'))
        elif o.get('main_item_unique_only') or (o.get('main_dynamic_pick') and _blk_fixed):
            _mrole = None
            # 固定套 + 动态分支：主品必须落在锚点槽（如 F02 锚点 role=食用油 → 特诺娜打头）。
            #   锚点槽是 block.anchor 生成的、排在配置槽之后，_fb_orig_idx 通常不为 0，
            #   只按 idx==0 取会取到大米，固定套的「锚点品牌打头」语义就丢了（2026-12-13 实测）。
            #   仅在动态分支开启时启用；main_item_unique_only 单独开启时沿用旧 idx==0 口径（零回归）。
            if _blk_fixed and o.get('main_dynamic_pick'):
                _anc_role = str(((blk or {}).get('anchor') or {}).get('role') or '')
                if _anc_role:
                    for _s in (res.get('slots') or []):
                        _n = str(_s.get('name') or '')
                        if _anc_role in _n or _n in _anc_role:
                            _mrole = _s.get('name')
                            break
            if _mrole is None:
                for _s in (res.get('slots') or []):
                    if int(_s.get('_fb_orig_idx', -1)) == 0:
                        _mrole = _s.get('name')
                        break
            _roles_here = cset.get('roles') or []
            _mi = _roles_here.index(_mrole) if (_mrole in _roles_here) else 0
            _pids_here = cset.get('pids') or []
            _main_pid = _pids_here[_mi] if _mi < len(_pids_here) else None
        items = []
        for pid, role in zip(cset['pids'], cset['roles']):
            r = by_pid[pid]
            sgroup = r.get('_season_group') or ''
            items.append({'pid': pid, 'role': role, 'brand': r['品牌'], 'name': r['品名'],
                          'is_main': (pid == _main_pid) if _main_pid else False,
                          'spec': r.get('规格') or '', 'inner': r.get('内配') or '',
                          'src': str(r.get('_src') or 'A')[:1], 'tier': r['_tier'],
                          'k': float(r[field]), 'm': float(r['市场价']),
                          'c': num(r.get('集采价')),
                          'season_level': (None if r.get('_season_level') is None
                                           else int(r['_season_level'])),
                          'season_group': sgroup,
                          # 该行所在槽位是否真的触发了该组（品类出现且占比达标）
                          'season_enforced': bool(sgroup and
                                                  sgroup in enforced_by_slot.get(role, set())),
                          # 该行所在槽位候选池内的最优层：qc 应拿它比，不能拿全局 best 比
                          'season_slot_best': (best_by_slot.get(role, {}).get(sgroup)
                                               if sgroup else None),
                          # 【定制】【入仓】标记（0=带标记，1=普通）与单件倍率，QC 逐件复核
                          'mark': int(r.get('_mark_level', 1)),
                          # 档期品牌优先命中（2026-12-08，12-01~02-28 生效，QC/说明页逐件核对）
                          'date_pref': bool(r.get('_date_pref')),
                          'gift': is_gift_product(r, rules),
                          # 装型（固定口径 47）：gift/practical/other，QC 按本字段与槽位声明核对
                          'pack_type': r.get('_pack_type') or pack_type_of(r, rules),
                          # 性质族：同一方案内不重复（QC 按价册复算，见 nature_map.py）
                          'nature': r.get('_nature') or '',
                          'nature_label': r.get('_nature_label') or '',
                          # 场景簇：同一方案只能服务一个场景（QC 按价册复算，见 scene_cluster.py）
                          'cluster': r.get('_cluster') or '',
                          'ratio': round((r['市场价'] / r[field]) if r.get(field) else 0, 3)})
        # 固定口径 63②：主品排第一、副品第二、其他殿后——只改展示顺序，不动选品/唯一性/枚举。
        #   item['role'] 存的是槽名，角色映射从 res['slots'] 取；is_main 强制置顶；组内保持枚举原序。
        if o.get('role_item_order'):
            _role_by_slot = {s['name']: str(s.get('role') or '').lower()
                             for s in (res.get('slots') or [])}
            _rank = {'main': 0, 'sub': 1, 'other': 2}
            _pos = {it['pid']: i for i, it in enumerate(items)}
            # 主品恒排 0，其余至少 1——否则全局角色推断把多个槽判成 main 时，
            # rank(main)=0 会与 is_main=0 平级、靠原序抢先，主品就掉到第二（2026-12-13 实测）。
            if o.get('main_dynamic_pick') and not _blk_fixed:
                # 动态主品模式：主品第一；余下按资质排（资质次优者当副品第二），
                # 使「主品第一、副品第二」口径在任意场景成立，不依赖槽位 role 声明。
                items.sort(key=lambda it: (
                    0 if it.get('is_main') else 1 + _main_quality_score(by_pid[it['pid']], o, field)[0],
                    _pos.get(it['pid'], 0)))
            else:
                items.sort(key=lambda it: (
                    0 if it.get('is_main')
                    else 1 + _rank.get(_role_by_slot.get(it['role'], ''), 3),
                    _pos.get(it['pid'], 0)))
        sk = sum(x['k'] for x in items)
        sm = sum(x['m'] for x in items)
        # 统一报价口径（2026-12-01）：成本加成保毛利为默认；显式 quote_ratio 走市场折价；
        # quote_fixed 最高优先。gen / min_margin 门槛 / QC 均调 calc_quote，口径一致。
        quote = calc_quote(sp, sk, sm)
        sets.append({'no': f'C{len(sets) + 1:02d}',
                     'scenario': blk['name'], 'scene': blk['scene'],
                     'scene_desc': blk['desc'], 'scene_index': bi + 1,
                     'fixed': bool(blk.get('fixed')), 'fixed_id': blk.get('fixed_id') or '',
                     'tier': blk.get('tier') or ('固定套' if blk.get('fixed') else ''),
                     'hot_pairs': cset.get('hot') or [],
                     'items': items,
                     'sum_k': round(sk, 2), 'sum_m': round(sm, 2),
                     'sum_c': round(sum(x['c'] or 0 for x in items), 2),
                     # 固定口径 66：粮油金额占比（按 Σ集采价），场景配了占比带时必须逐套复算
                     'staple_share': staple_share_of(items, by_pid),
                     'ratio': round(sm / sk, 3) if sk else 0, 'quote': quote,
                     'margin': round((quote - sk) / quote, 4) if quote else 0,
                     'score': cset['score']})
        # 固定口径 67：结构配比实测（仅启用模板时写入，未启用逐字节零回归）
        _ptc = rules.get('proportion_template') or {}
        if _ptc.get('active'):
            _pvals = [num(by_pid[it['pid']].get('代发价')) for it in items]
            _pfit, _psh = None, None
            if all(v is not None for v in _pvals) and sum(_pvals) > 0:
                _ptot = sum(_pvals)
                _psh = sorted([round(v / _ptot, 4) for v in _pvals], reverse=True)
                _pfit = proportion_fit(_pvals, _ptc.get('shares') or [])
            sets[-1]['prop_fit'] = round(_pfit, 4) if _pfit is not None else None
            sets[-1]['prop_shares'] = _psh

    # 放宽补出的套打 fallback_levels 标记（如 ["L2","L4"]），QC ⑳ 与说明页逐套对应
    if fb_meta is not None:
        for s in sets:
            lv = fb_sig_levels.get(tuple(sorted(it['pid'] for it in s['items']))) or []
            if lv:
                s['fallback_levels'] = list(lv)
                fb_meta['marked_sets'].append({'no': s['no'],
                                               'scene': s.get('scenario') or '',
                                               'levels': list(lv)})
        if fb_meta.get('diagnosis'):
            print('  [warn] ' + fb_meta['diagnosis'])

    scn_meta = []
    for i, res in enumerate(results, 1):
        blk = res['block']
        g = blk.get('gate') or {}
        scn_meta.append({
            'index': i, 'name': blk['name'], 'scene': blk['scene'], 'desc': blk['desc'],
            'fixed': bool(blk.get('fixed')), 'fixed_id': blk.get('fixed_id') or '',
            # 场景簇：允许哪几簇、怎么判出来的（QC 按这两项逐套复算）
            'clusters': list(g.get('allowed') or []),
            'cluster_mode': g.get('mode') or 'off',
            'cluster_source': g.get('source') or '',
            'slots': [{'name': sl['name'], 'count': int(sl.get('count', 1)),
                       'count_max': max(int(sl.get('count', 1)),
                                        int(sl.get('count_max', sl.get('count', 1)))),
                       'pack_type': slot_pack_type(sl),
                       # 固定口径 66：单位成本门槛（元/L 或元/kg），未配为 None
                       'unit_price_max': sl.get('unit_price_max'),
                       'unit_price_min': sl.get('unit_price_min'),
                       'unit_price_unit': sl.get('unit_price_unit') or 'auto'}
                      for sl in blk['slots']],
            # 固定口径 66：粮油结构约束（金额占比 + 件数占比），未配 enabled=False
            'staple_share': {
                'enabled': any(num((blk.get('other') or {}).get(k)) is not None for k in
                               ('staple_share_min', 'staple_share_max',
                                'staple_count_min', 'staple_count_max')),
                'min': num((blk.get('other') or {}).get('staple_share_min')),
                'max': num((blk.get('other') or {}).get('staple_share_max')),
                'count_min': num((blk.get('other') or {}).get('staple_count_min')),
                'count_max': num((blk.get('other') or {}).get('staple_count_max')),
                'natures': list((blk.get('other') or {}).get('staple_natures')
                                or (rules['other'].get('staple_natures') or DEFAULT_STAPLE_NATURES)),
            },
            'price_range': [res['price']['sum_min'], res['price']['sum_max']],
            # 场景级倍率门槛：qc 必须按它判，否则「为用真实市场价品牌而单独放宽某套」会被误判违规
            'ratio_min': res['price'].get('ratio_min', p['ratio_min']),
            # 2026-12-09 固定口径 32：场景级派生下限，qc_combo 按它逐套复算（固定套同样写入）
            'market_sum_tier': res['price'].get('_market_sum_tier'),
            'quote_fixed': res['price'].get('quote_fixed'),
            'reach': [round(res['lo'], 1), round(res['hi'], 1)],
            'max_sets': res['quota'],
            'sets': sum(1 for bi, _ in picked if bi == i - 1),
            'found': len(res['found']),
            'hot_pairs': [pair_label(x) for x in blk['hot']],
            'season_mode': res['sea_mode'],
        })

    # 固定套逐条结论：ok / skipped（kind: no_anchor|slot_empty|budget|no_combo|config）
    for blk in blocks:
        if not blk.get('fixed'):
            continue
        fid = blk['fixed_id']
        idx = next((i for i, r in enumerate(results) if r['block'] is blk), None)
        n = sum(1 for bi, _ in picked if idx is not None and bi == idx)
        err = fixed_err.get(fid) or {}
        if n:
            status, kind, reason = 'ok', '', ''
        else:
            status = 'skipped'
            kind = err.get('kind') or 'no_combo'
            reason = err.get('reason') or ('候选组合 0 个（价格/倍率/去重被卡住）' if idx is not None
                                           else '未能求解')
        pc = blk['price']
        rec = {'id': fid, 'name': blk['name'], 'status': status,
               'kind': kind, 'reason': reason, 'sets': n,
               'group': blk.get('fixed_group') or 'chunjie',
               'tier': blk.get('tier') or '',
               'price_follow': blk.get('price_follow'),
               'anchor_role': (blk.get('anchor') or {}).get('role') or '',
               'anchor_match': (blk.get('anchor') or {}).get('match') or [],
               'anchor_exclude': (blk.get('anchor') or {}).get('exclude_any') or [],
               'price_range': [pc.get('sum_min', p['sum_min']),
                               pc.get('sum_max', p['sum_max'])]}
        grp = blk.get('fixed_group') or 'chunjie'
        (always_items if grp == 'always' else
         brand_items if grp == 'brand' else fixed_items).append(rec)
    for f in fixed_items + always_items + brand_items:
        if f['status'] == 'ok':
            continue
        print(f'  [warn] 固定套 {f["id"]}「{f["name"]}」（{f.get("tier") or "-"}）'
              f'本版未出套：{f["reason"]}')

    sea_mode_final = ('score(auto)' if any(r['sea_mode'] == 'score(auto)'
                                           for r in results) else
                      (sea.get('mode', 'score') if groups else 'off'))
    seasonal_meta = {'active': False, 'reason': sea.get('reason', '未配置')}
    if groups:
        seasonal_meta = {'active': True, 'name': sea.get('name'), 'window': sea.get('window'),
                         'today': sea.get('today'), 'mode': sea_mode_final, 'groups': season_info,
                         'attach': sea.get('attach') or 'category_present',
                         'min_share': (0.5 if num(sea.get('min_share')) is None
                                       else float(num(sea.get('min_share'))))}
    if n_fixed_cfg:
        seasonal_meta.update({'fixed_sets': {'enabled': bool(fixed_on), 'reason': fixed_reason,
                                             'configured': n_fixed_cfg, 'items': fixed_items}})

    # 常驻固定套（上海品牌套）与全局选品口径的结论，QC 与说明页都从这里取，别自己在别处拼
    always_meta = {'enabled': bool(always_on), 'reason': always_reason,
                   'configured': n_always_cfg, 'items': always_items}
    brand_meta = {'enabled': bool(brand_on), 'reason': brand_reason,
                  'theme': (rules.get('fixed_brand') or {}).get('theme') or '-',
                  'configured': n_brand_cfg, 'items': brand_items}
    mark_slots = {'slots': 0, 'narrowed': 0, 'fallback': 0, 'brand_relaxed': [],
                  'marked': 0, 'mid': 0, 'narrowed_l0': 0, 'narrowed_l1': 0,
                  'narrowed_l2': 0, 'narrowed_l3': 0,
                  'three_tier': len(o.get('mark_tiers') or []) >= 3,
                  'tier_count': len(o.get('mark_tiers') or []), 'layers': []}
    for res in results:
        mark_slots['brand_relaxed'] += list(res.get('brand_relaxed') or [])
        ms = res.get('mark') or {}
        mark_slots['slots'] += int(ms.get('slots') or 0)
        mark_slots['narrowed'] += int(ms.get('narrowed') or 0)
        mark_slots['fallback'] += int(ms.get('fallback') or 0)
        for k in ('marked', 'mid', 'narrowed_l0', 'narrowed_l1', 'narrowed_l2', 'narrowed_l3'):
            mark_slots[k] += int(ms.get(k) or 0)
        mark_slots['layers'] += list(ms.get('layers') or [])

    # 低倍率兜底结论（用户 2026-11-23）：哪些场景可达倍率掉到软门槛以下、出了几套备选
    low_meta = {'floor': num((rules.get('low_ratio') or {}).get('soft_floor')),
                'alts': int(num((rules.get('low_ratio') or {}).get('alt_sets')) or 0),
                'scenes': []}
    for i, res in enumerate(results, 1):
        low = res.get('low')
        if not low:
            continue
        low_meta['scenes'].append({**low, 'index': i,
                                   'sets': sum(1 for bi, _ in picked if bi == i - 1)})
    if low_meta['scenes']:
        print('  低倍率兜底：%s' % '；'.join(
            '%s 最高 %.2fx → 已按品牌优先排序、出 %d 套'
            % (x.get('scene') or '场景%d' % x['index'], x['best'], x['sets'])
            for x in low_meta['scenes']))
    # 2026-12-04 固定口径 21：招牌三口径留痕（双标签 / 品牌等级优先不按倍率 /
    # 露出更多不同产品与品牌）。固定套不算「正常档位」，不参与双标签/品牌唯一披露。
    normal_blocks = [b for b in blocks
                     if not (b.get('fixed') or b.get('fixed_id'))]
    dual_tag = lambda b: (('备注 不含 独家' in (b.get('exclude') or [])) and
                          ('备注 不含 入仓' in (b.get('exclude') or [])))
    sel_meta = {'item_ratio_min': p.get('item_ratio_min'),
                'item_ratio_max': p.get('item_ratio_max'),
                'brand_allow': list(o.get('brand_allow') or []),
                'brand_allow_anchor': list(o.get('brand_allow_anchor') or []),
                'shanghai': list(rules.get('brands_shanghai') or []),
                'mark_field': o.get('mark_field') or '备注',
                'mark_prefer': list(o.get('mark_prefer') or []),
                'mark_tiers': list(o.get('mark_tiers') or []),
                'mark_tier_ok': list(o.get('mark_tier_ok') or []),
                'mark_slots': mark_slots,
                'brand_tier_group': bool(o.get('brand_tier_group')),
                'brand_tier_order': list(o.get('brand_tier_order') or ['S', 'A', 'B']),
                'links': dict(o.get('link_policy') or {}),
                'low_ratio': low_meta,
                'top_priority': dict((rules.get('selection') or {}).get('top_priority') or {}),
                'gift_only': bool(o.get('gift_only')),
                'gift_words': list(o.get('gift_words') or GIFT_WORDS),
                # 固定口径 47：装型模式披露。active=任一槽位声明 pack_type；
                # slots 汇总每个槽位的装型声明，让说明页/QC 自证。
                'pack_type': {
                    'active': pack_active,
                    'gift_only_global': bool(o.get('gift_only')),
                    'practical_words': list(o.get('practical_words') or PRACTICAL_WORDS),
                    'slots': [{'scene': str(s.get('name') or ''),
                               'slot': str(sl.get('name') or ''),
                               'pack_type': slot_pack_type(sl)}
                              for s in scn_meta for sl in (s.get('slots') or [])
                              if sl.get('pack_type')],
                },
                'reuse': reuse_meta,
                'dual_brand': {
                    'tag_filter': bool(normal_blocks and all(dual_tag(b) for b in normal_blocks)),
                    'tag_filter_scenes': [str(b.get('name') or '') for b in normal_blocks
                                          if dual_tag(b)],
                    'rank_by_brand_tier': bool(o.get('rank_by_brand_tier')),
                    'name_unique_scope': name_scope,
                    'brand_unique_scope': str(o.get('brand_unique_scope') or name_scope),
                    'brand_unique_global': bool(o.get('brand_unique_across_sets')),
                    'brand_unique_scenes': [str(b.get('name') or '') for b in normal_blocks
                                            if (b.get('other') or {}).get('brand_unique_across_sets')],
                    'brand_unique_tiers': [str(b.get('tier') or '') for b in normal_blocks
                                           if (b.get('other') or {}).get('brand_unique_across_sets')],
                    'brand_max_sets': int(o.get('brand_max_sets', 2)),
                    'brand_cap_hard': bool(o.get('brand_cap_hard')),
                }}
    # 性质族：哪些族真的进了方案、每族用了几件（说明页与 QC 逐套复算用）
    nat_cfg = nature_map.load()
    nat_used = {}
    for s in sets:
        for it in s.get('items') or []:
            k = it.get('nature') or ''
            if k:
                nat_used[k] = nat_used.get(k, 0) + 1
    nature_meta = {'enabled': bool(rules['category'].get('unique_nature', True)),
                   'subcat': bool(rules['category'].get('unique_subcat', True)),
                   'families': len(nat_cfg.get('families') or []),
                   'version': nat_cfg.get('version'),
                   'file': 'assets/nature.rules.json',
                   'used': dict(sorted(nat_used.items(), key=lambda x: -x[1])),
                   'labels': {k: nature_map.label_of(k, nat_cfg) for k in nat_used}}

    # 场景簇（用户 2026-11-24，优先级最高）：哪些场景允许哪几簇、有没有场景因簇规则跳过
    cl_used = {}
    cl_unjudged = 0
    for s in sets:
        for it in s.get('items') or []:
            k = it.get('cluster') or ''
            if k:
                cl_used[k] = cl_used.get(k, 0) + 1
            else:
                cl_unjudged += 1
    cluster_meta = {
        'enabled': bool(cl_cfg.get('enabled', True)),
        'version': cl_cfg.get('version'),
        'file': 'assets/scene.clusters.json',
        'default_mode': cl_cfg.get('default_mode') or 'single',
        'clusters': [{'key': c['key'], 'label': c['label'], 'natures': len(c['natures'])}
                     for c in cl_cfg.get('clusters') or []],
        'blocks': [{'name': (b.get('name') or ''),
                    'mode': (b.get('gate') or {}).get('mode') or 'off',
                    'allowed': list((b.get('gate') or {}).get('allowed') or []),
                    'source': (b.get('gate') or {}).get('source') or '',
                    'fixed': bool(b.get('fixed')), 'fixed_id': b.get('fixed_id') or ''}
                   for b in blocks],
        'skipped': cluster_skips,
        'used': dict(sorted(cl_used.items(), key=lambda x: -x[1])),
        'labels': {k: scene_cluster.label_of(k, cl_cfg) for k in cl_used},
        'unjudged_items': cl_unjudged,
        'pool': dict(sorted(cl_stat['by_cluster'].items(), key=lambda x: -x[1])),
        'pool_unjudged': cl_stat['unjudged'],
    }
    if cluster_meta['enabled']:
        print('  场景簇：' + '；'.join(
            '%s%s → %s' % ('[固定套]' if x['fixed'] else '', x['name'],
                           '不做簇约束' if x['mode'] == 'off'
                           else ('＋'.join(scene_cluster.label_of(k, cl_cfg) for k in x['allowed'])
                                 if x['allowed'] else '同一套只能同簇'))
            for x in cluster_meta['blocks']))

    stats = {'evaluated': sum(r['stats']['evaluated'] for r in results),
             'price_range': sum(r['stats']['price_range'] for r in results),
             'ratio': sum(r['stats']['ratio'] for r in results),
             'market_sum_tier': sum(r['stats'].get('market_sum_tier', 0) for r in results),
             'brand_dup': sum(r['stats']['brand_dup'] for r in results),
             'subcat_dup': sum(r['stats']['subcat_dup'] for r in results),
             'nature_dup': sum(r['stats']['nature_dup'] for r in results),
             'scene_mix': sum(r['stats'].get('scene_mix', 0) for r in results),
             'item_count': sum(r['stats']['item_count'] for r in results),
             'passed': sum(r['stats']['passed'] for r in results)}

    catalog_rows = sum(bool(r.get('_catalog_status')) for r in base_all)
    res = {'meta': {'name': rules['name'], 'field': field,
                     'catalog': {'enabled': bool(catalog_rows),
                                 'version': catalog_runtime.CATALOG_VERSION if catalog_rows else '',
                                 'classified_items': catalog_rows,
                                 'online_document_modified': False},
                     'sum_range': [p['sum_min'], p['sum_max']], 'ratio_min': p['ratio_min'],
                     # 2026-12-09 固定口径 32：整份汇总只写一次，不进 combos.json 明细
                     'market_sum_tier': {
                         'enabled': bool(num(p.get('market_sum_tier_ratio')) or 0),
                         'ratio': num(p.get('market_sum_tier_ratio')) or 0,
                         'fixed_exempt': bool(o.get('mst_fixed_exempt')),
                         'infinite_budget_max': (num(o.get('mst_infinite_budget_max')) or 1e8)},
                     'slots': [s['name'] for res in results for s in res['block']['slots']],
                     'quote_ratio': p['quote_ratio'],
                     'margin_min': p['margin_min'],
                     'quote_mode': ('fixed' if p.get('quote_fixed') else
                                    ('market' if p['quote_ratio'] is not None else 'cost_plus')),
                     'scene_mode': mode,
                     'scenarios': scn_meta,
                     'name_unique_scope': name_scope,
                     # 用户 2026-12-11 两个可选开关：场景化锚点套 / 主品唯一模式
                     'anchor_scene_sets': bool(o.get('anchor_scene_sets')),
                     'main_item_unique_only': bool(o.get('main_item_unique_only')),
                     # 固定口径 62：主品智能选 / 三层角色 / 按场景常开
                     'main_item_auto_pick': bool(o.get('main_item_auto_pick')),
                     'role_tier': bool(o.get('role_tier')),
                     # 固定口径 63：固定套配槽角色继承 / 主品副品展示排序
                     'fixed_slot_role_inherit': bool(o.get('fixed_slot_role_inherit')),
                     'role_item_order': bool(o.get('role_item_order')),
                     # 固定口径 64：全局角色推断 / 主品动态分支 / 独家品突破礼盒限制
                     'slot_role_inherit_all': bool(o.get('slot_role_inherit_all')),
                     'main_dynamic_pick': bool(o.get('main_dynamic_pick')),
                     'exclusive_pass_gift': bool(o.get('exclusive_pass_gift')),
                     'main_quality_weights': (o.get('main_quality_weights') or {}),
                     # 固定口径 65：主品单品/品名全局独占
                     'main_pid_exclusive': bool(o.get('main_pid_exclusive')),
                     'sub_item_max_sets': int(num(o.get('sub_item_max_sets')) or 0),
                     'main_unique_auto_opened': bool(o.get('_main_unique_auto_opened')),
                     'role_map': {s.get('name'): s.get('role', '')
                                  for b in blocks for s in (b.get('slots') or [])
                                  if s.get('role')},
                     'seasonal': seasonal_meta,
                     'date_prefer': {k: (v if k != 'prefer_products' else
                                         [{'brand': pr.get('brand'),
                                           'label': pr.get('label') or pr.get('brand')}
                                          for pr in (v or [])])
                                     for k, v in (rules.get('date_prefer') or {}).items()
                                     if not str(k).startswith('_')},
                     'fixed_always': always_meta,
                     'fixed_brand': brand_meta,
                     # 2026-12-09 固定套预算跟随档位：follow=按档位展开并入档位表 / legacy=旧机制
                     'fixed_price_follow': follow_meta,
                     # 2026-12-10 固定口径 39：品类条件防呆归一化报告（QC ⑲ 用同一函数复算比对）
                     'slot_cond': slot_cond.report_fingerprint(_slot_report),
                     'selection': sel_meta,
                     'nature': nature_meta,
                     'scene_cluster': cluster_meta,
                     'unique_rules': {'brand_unique_in_set': bool(o['brand_unique_in_set']),
                                      'brand_unique_across_sets':
                                          bool(o.get('brand_unique_across_sets')),
                                      'name_unique_in_set': bool(o['name_unique_in_set']),
                                      'name_unique_across_sets':
                                          bool(o.get('name_unique_across_sets')),
                                      'unique_nature': bool(rules['category'].get('unique_nature', True)),
                                      'name_max_reuse': int(o.get('name_max_reuse', 1))}},
            'stats': {**stats, 'pool': len(base), 'picked': len(sets)},
            'sets': sets}
    if fb_meta is not None:
        # 降级放宽（2026-12-11）：关闭（fallback_relax=false）时整键不写，
        # combos.json 输出与改动前逐字节一致（回归红线）
        res['meta']['fallback_relax'] = fb_meta
    # 固定口径 67：结构配比模板（仅在启用时写 meta，未启用整键不写 → 逐字节零回归）
    _ptm = rules.get('proportion_template') or {}
    if _ptm.get('active'):
        res['meta']['proportion_template'] = {
            'active': True, 'id': _ptm.get('id'), 'label': _ptm.get('label'),
            'n': _ptm.get('n'), 'kind': _ptm.get('kind'), 'equal': bool(_ptm.get('equal')),
            'shares': list(_ptm.get('shares') or []),
            'basis': _ptm.get('basis') or '代发价', 'weight': _ptm.get('weight'),
            'sets': [{'no': s['no'], 'scene': s.get('scenario') or '',
                      'n': len(s.get('items') or []),
                      'fit': s.get('prop_fit'), 'shares': s.get('prop_shares')}
                     for s in sets],
            'note': '软参考：只进 score_set 排序加分，不剪枝、不卡硬约束；并重=各件平权不指定主品；'
                    '件数与模板不符的套不参与（fit=null）',
        }
    return res


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--pool', required=True)
    ap.add_argument('--catalog', default='', help='主选品目录；默认使用技能内置目录')
    ap.add_argument('--no-catalog', action='store_true', help='本次显式回退全量产品池')
    ap.add_argument('--rules', required=True)
    ap.add_argument('--engine', default='', choices=['', 'dfs', 'cpsat'],
                    help='组合枚举引擎：留空=按 rules.other.engine（缺省 dfs）；'
                         'dfs=剪枝枚举；cpsat=OR-Tools CP-SAT。2026-12-16 修复：default 由 dfs '
                         '改为空，避免 CLI 默认值覆盖 rules 里显式写的 engine=cpsat')
    ap.add_argument('--out', default='',
                    help='combos.json 输出路径；--estimate-only 时可省略')
    ap.add_argument('--estimate-only', action='store_true',
                    help='套数预估（2026-12-10 固定口径 44）：只枚举打分、不渲染不写文件，'
                         '打印各场景实出/配额与固定套预算冲突；退出码 0=可出满，4=有 shortfall/冲突')
    ap.add_argument('--today', default='', help='按指定日期判断活动窗口（YYYY-MM-DD，调试/回溯用）')
    ap.add_argument('--seasonal-mode', default='', choices=['', 'strict', 'score', 'off'],
                    help='覆盖春节限定模式：strict=有首选必须用首选 / score=只加分 / off=关闭')
    ap.add_argument('--no-seasonal', action='store_true', help='本次关闭季节限定优先规则')
    ap.add_argument('--fixed-sets', dest='fixed_sets', action='store_true',
                    help='本次强制追加春节固定套（不看任务是否春节主题）')
    ap.add_argument('--no-fixed-sets', dest='fixed_sets', action='store_false',
                    help='本次不追加春节固定套')
    ap.set_defaults(fixed_sets=None)
    ap.add_argument('--no-always-sets', dest='always_sets', action='store_false',
                    help='本次不追加常驻固定套（上海品牌套）')
    ap.add_argument('--always-sets', dest='always_sets', action='store_true',
                    help='本次强制追加常驻固定套（默认已是常开，只在配置里关掉时才需要）')
    ap.set_defaults(always_sets=None)
    ap.add_argument('--no-brand-sets', dest='brand_sets', action='store_false',
                    help='本次不追加品牌锚点固定套（紫燕/科尔沁/袋鼠先生）')
    ap.add_argument('--brand-sets', dest='brand_sets', action='store_true',
                    help='本次强制追加品牌锚点固定套（默认按主题自动二选一）')
    ap.set_defaults(brand_sets=None)
    ap.add_argument('--no-scene-cluster', dest='scene_cluster', action='store_false',
                    help='本次不做场景簇约束（一个方案一个场景是最高优先级规则，'
                         '只有用户明确要求「允许一套混场景」时才用）')
    ap.set_defaults(scene_cluster=None)
    ap.add_argument('--no-date-prefer', dest='date_prefer', action='store_false',
                    help='本次关闭档期品牌优先（12-01~02-28 默认开启：'
                         '优先出包含周黑鸭/特诺娜/袋鼠先生/指定纽仕兰 3.6g 牛奶的方案）')
    ap.add_argument('--date-prefer', dest='date_prefer', action='store_true',
                    help='本次强制开启档期品牌优先（默认按日期自动判定）')
    ap.set_defaults(date_prefer=None)
    ap.add_argument('--no-fallback-relax', dest='fallback_relax', action='store_false',
                    help='关闭降级放宽阶梯（2026-12-11 默认开）：实出不足配额时不再自动逐级放宽')
    ap.set_defaults(fallback_relax=None)
    ap.add_argument('--fallback-ladder', default='',
                    help='覆盖放宽阶梯（如 L1,L3；写 L6 = 显式授权跨套复用，默认阶梯不含 L6）')
    ap.add_argument('--fallback-tolerance', type=float, default=None,
                    help='覆盖合计容差（L4 用，默认 0.06）')
    args = ap.parse_args()

    rules = load_rules(args.rules, today=args.today or None,
                       seasonal_mode='off' if args.no_seasonal else (args.seasonal_mode or None))
    # 组合枚举引擎（2026-12-13）：dfs / cpsat，写进 other.engine，block_rules 透传，solve_block 读
    if args.engine:
        rules.setdefault('other', {})['engine'] = args.engine
    # 命令行开关只覆盖本次：写进 seasonal.fixed_sets_enabled，配置里的 auto 不被改掉
    if args.fixed_sets is not None and isinstance(rules.get('seasonal'), dict):
        rules['seasonal']['fixed_sets_enabled'] = bool(args.fixed_sets)
    # 常驻固定套同理：只覆盖本次，配置里的 enabled 不被改掉
    if args.always_sets is not None and isinstance(rules.get('fixed_always'), dict):
        rules['fixed_always']['enabled'] = bool(args.always_sets)
    if args.brand_sets is not None and isinstance(rules.get('fixed_brand'), dict):
        rules['fixed_brand']['enabled'] = bool(args.brand_sets)
    # 场景簇同理：命令行 --no-scene-cluster 只覆盖本次，不写进配置文件
    if args.scene_cluster is False and isinstance(rules.get('scene_cluster'), dict):
        rules['scene_cluster']['enabled'] = False
    # 档期品牌优先同理：命令行开关只覆盖本次（--no-date-prefer 关 / --date-prefer 强制开）
    if args.date_prefer is not None and isinstance(rules.get('date_prefer'), dict):
        rules['date_prefer']['enabled'] = bool(args.date_prefer)
        if args.date_prefer:
            rules['date_prefer']['active'] = True
            rules['date_prefer']['reason'] = '按参数强制开启'
        else:
            rules['date_prefer']['active'] = False
            rules['date_prefer']['reason'] = '按参数关闭'
    # 降级放宽（2026-12-11）同理：CLI 只覆盖本次，不写进配置文件
    if args.fallback_relax is not None:
        rules.setdefault('other', {})['fallback_relax'] = bool(args.fallback_relax)
    if args.fallback_ladder:
        rules.setdefault('other', {})['fallback_ladder'] = args.fallback_ladder
    if args.fallback_tolerance is not None:
        rules.setdefault('other', {})['fallback_tolerance'] = args.fallback_tolerance
    rows = load_pool(args.pool)
    catalog = None
    if not args.no_catalog:
        try:
            catalog = catalog_runtime.resolve_catalog(args.catalog, rules)
        except FileNotFoundError as exc:
            print('[中止] %s' % exc)
            return 2
    if catalog and not any(r.get('_catalog_status') for r in rows):
        # 单独运行 gen_combo 时也默认按目录选品，不依赖流水线先产活跃池。
        import pool_catalog
        active_path = Path(args.out).with_name('products_active.jsonl')
        pool_catalog.apply_catalog(args.pool, catalog, active_path)
        rows = load_pool(active_path)
    elif catalog:
        print('[主选品目录] 使用已按目录过滤的活跃池：%d 件' % len(rows))
    res = gen(rules, rows)

    if args.estimate_only:
        # skillopt4（2026-12-10，固定口径 44）：套数预估——gen 的完整枚举+挑选已经跑完，
        # 这里只读结论不落盘不渲染，供改规则迭代时先看「预计可出几套」，把塌套数挡在渲染前。
        # 退出码 0 = 各场景可出满且无固定套预算冲突；4 = 有 shortfall 或固定套预算冲突。
        print('== 套数预估（--estimate-only：只枚举不渲染、不写文件） ==')
        # 降级放宽留痕（2026-12-11）：触发过阶梯就把每级动作与补出套数打出来
        _fbm = res['meta'].get('fallback_relax') or {}
        if _fbm.get('enabled'):
            for _t in _fbm.get('trace') or []:
                _gain = ('，补出 %d 套' % _t['sets_gained']) if _t.get('sets_gained') else ''
                print('  [放宽 %s] %s：%s（%s → %s）%s'
                      % (_t.get('level'), _t.get('scene') or '-',
                         _t.get('action') or '-',
                         json.dumps(_t.get('before'), ensure_ascii=False, default=str),
                         json.dumps(_t.get('after'), ensure_ascii=False, default=str), _gain))
        if _fbm.get('diagnosis'):
            print('  [warn] ' + _fbm['diagnosis'])
        ok = True
        for sc in res['meta'].get('scenarios') or []:
            got, quota = int(sc.get('sets') or 0), int(sc.get('max_sets') or 0)
            short = '' if got >= quota else '  <-- 少出 %d 套' % (quota - got)
            if got < quota:
                ok = False
            print('  %s「%s」实出 %d / 配额 %d｜候选组合 %d 个｜可达 %s%s'
                  % ('固定套' if sc.get('fixed') else '场景', sc.get('name'), got, quota,
                     sc.get('found'), sc.get('reach'), short))
        _blocked = []
        for _gk in ('fixed_always', 'fixed_brand'):
            for _it in (res['meta'].get(_gk) or {}).get('items') or []:
                if _it.get('status') == 'skipped' and _it.get('kind') == 'budget':
                    _blocked.append(_it)
        for _it in ((res['meta'].get('seasonal') or {}).get('fixed_sets') or {}).get('items') or []:
            if _it.get('status') == 'skipped' and _it.get('kind') == 'budget':
                _blocked.append(_it)
        for _it in _blocked:
            ok = False
            print('  [冲突] 固定套 %s「%s」（%s档）：%s'
                  % (_it.get('id'), _it.get('name'), _it.get('tier') or '-', _it.get('reason')))
        print('预估结论：%s（退出码 %d）'
              % ('可出满配额、无固定套预算冲突' if ok else '有 shortfall 或固定套预算冲突',
                 0 if ok else 4))
        return 0 if ok else 4

    if not args.out:
        print('[中止] 未指定 --out（非 --estimate-only 模式必须给出输出路径）')
        return 2
    Path(args.out).parent.mkdir(parents=True, exist_ok=True)
    Path(args.out).write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding='utf-8')

    fld = res['meta']['field']
    print(f'== 入选 {len(res["sets"])} 套 ==')
    for s in res['sets']:
        comp = ' + '.join(f"{x['brand']}{x['k']:.0f}" for x in s['items'])
        hot = f" | 热门搭配 {'/'.join(s['hot_pairs'])}" if s.get('hot_pairs') else ''
        scn = f"[{s['scenario']}] " if s.get('scenario') else ''
        tag = f"[固定套 {s['fixed_id']}] " if s.get('fixed') else ''
        print(f"  {s['no']} {tag}{scn}{fld} {s['sum_k']:.1f} 市场 {s['sum_m']:.0f} "
              f"{s['ratio']:.2f}x 报价 {s['quote']} 毛利 {s['margin']:.0%}{hot} | {comp}")
    for sc in res['meta'].get('scenarios') or []:
        print(f"  {'固定套' if sc.get('fixed') else '场景'}「{sc['name']}」{sc['sets']} 套 / 配额 "
              f"{sc['max_sets']}，候选组合 {sc['found']} 个，可达 {sc['reach']}")
    fs = (res['meta'].get('seasonal') or {}).get('fixed_sets') or {}
    if fs.get('items'):
        ok = sum(1 for x in fs['items'] if x.get('status') == 'ok')
        print(f"  春节固定套：{ok}/{len(fs['items'])} 套已产出"
              f"（{'启用' if fs.get('enabled') else '未启用：' + str(fs.get('reason'))}）")
    elif fs:
        print(f"  春节固定套：本次未追加（{fs.get('reason')}）")
    fa = (res['meta'].get('fixed_always') or {})
    if fa.get('items'):
        ok = sum(1 for x in fa['items'] if x.get('status') == 'ok')
        print(f"  常驻固定套（上海品牌套）：{ok}/{len(fa['items'])} 套已产出"
              f"（{'启用' if fa.get('enabled') else '未启用：' + str(fa.get('reason'))}）")
    elif fa:
        print(f"  常驻固定套：本次未追加（{fa.get('reason')}）")
    sel = res['meta'].get('selection') or {}
    _lbl = str(sel.get('mark_label') or '标记产品')
    if sel.get('mark_slots', {}).get('slots'):
        ms = sel['mark_slots']
        if int(ms.get('tier_count') or 0) >= 4:
            picked_counts = {i: 0 for i in range(4)}
            for cb in res.get('sets') or []:
                for it in cb.get('items') or []:
                    picked_counts[int(it.get('mark', 1))] = picked_counts.get(int(it.get('mark', 1)), 0) + 1
            print('  选品四档优先：方案内 独家+入仓 %d 件 / 仅独家 %d 件 / 知名品牌 %d 件 / '
                  '其他合适搭配 %d 件；槽位收敛到第 0/1/2/3 档 %d/%d/%d/%d 个、回退 %d 个'
                  % (picked_counts.get(0, 0), picked_counts.get(1, 0), picked_counts.get(2, 0),
                     picked_counts.get(3, 0), ms.get('narrowed_l0', 0), ms.get('narrowed_l1', 0),
                     ms.get('narrowed_l2', 0), ms.get('narrowed_l3', 0), ms.get('fallback', 0)))
        elif ms.get('three_tier'):
            print(f"  选品三层优先：{ms['slots']} 个槽位中，收敛到{_lbl} {ms.get('narrowed_l0', 0)} 个、"
                  f"{_lbl}＋知名品牌 {ms.get('narrowed_l1', 0)} 个、回退其他产品 {ms['fallback']} 个")
        else:
            print(f"  【{'】【'.join(sel.get('mark_prefer') or [])}】优先："
                  f"{ms['narrowed']}/{ms['slots']} 个槽位收敛到标记款，回退 {ms['fallback']} 个")
    lr = (sel.get('low_ratio') or {}).get('scenes') or []
    if lr:
        print('  低倍率兜底场景：%s' % '、'.join('%s(%.2fx)' % (x.get('scene'), x['best']) for x in lr))
    ru = sel.get('reuse') or {}
    n_it, n_mk = int(ru.get('items') or 0), int(ru.get('marked_items') or 0)
    if n_it and (sel.get('mark_prefer') or []):
        print('  同档位口径：%s %d/%d 件（%.0f%%）｜重复品名 %d 个｜品名唯一%s'
              % (_lbl, n_mk, n_it, 100.0 * n_mk / n_it, len(ru.get('name_dups') or []),
                 '（硬约束，未放宽）' if ru.get('name_hard') else '（已允许兜底复用）'))
    if ru.get('relax_level'):
        print(f"  品名/品牌去重：已放宽到复用（重复品名 {len(ru.get('name_dups') or [])} 个）")
    for x in ru.get('shortfall') or []:
        print('  [warn] 场景「%s」因「同一档位品名唯一」少出 %d 套（配额 %d，实出 %d）：'
              '这是最高优先级规则的代价，不许放宽复用；要更多套就换槽位品类、扩候选或拆档位'
              % (x.get('scene'), int(x['quota']) - int(x['got']), int(x['quota']), int(x['got'])))
    print(f'  产出 -> {args.out}')


if __name__ == '__main__':
    sys.exit(main())
