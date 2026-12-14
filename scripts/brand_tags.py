# -*- coding: utf-8 -*-
"""品牌标签判定：上海品牌 / 品上海 / 进博会品牌。

三个标签的品牌级事实来源（不要在目录里凭印象手改）：
  - 上海品牌、别名、已排除外地品牌：assets/shanghai.brands.json
  - 目录页「品上海」标注：assets/shanghai_expo.brands.xlsx「上海品牌」sheet 的「目录页标注」列
    （该表缺登记时回退 shanghai.brands.json 的 catalog_tag）
  - 进博会背景：assets/expo.brands.json（仅「参展商」计入；采购商/随展团展品/无记录自 2026-12-10 起仅作审计留痕、一律打 /）

标签值全部是展示文本；`/` 表示未登记或无该标签（占位符沿用全局规则）。
上海品牌/品上海按 × / x / 「、」拆分后逐段判定，任一段命中即打标；
进博会身份按品牌整串精确判定，联名款不继承成分品牌身份。
"""
import json
import re
from functools import lru_cache
from pathlib import Path

HERE = Path(__file__).resolve().parent
SKILL = HERE.parent
SHANGHAI_JSON = SKILL / 'assets' / 'shanghai.brands.json'
EXPO_JSON = SKILL / 'assets' / 'expo.brands.json'
SPECIAL_XLSX = SKILL / 'assets' / 'shanghai_expo.brands.xlsx'

FIELDS = ('shanghai_brand', 'pinshanghai', 'expo_brand')
HEADERS = {
    'shanghai_brand': '上海品牌',
    'pinshanghai': '品上海',
    'expo_brand': '进博会品牌',
}
EMPTY = '/'

# 四个 key 全部保留（_sources()/describe() 仍遍历，删除会破坏遍历与审计留痕）；
# 2026-12-10 严口径：仅 exhibitors（参展商）计入标签，其余三类已停用、一律打 /。
EXPO_ROLE = {
    'exhibitors': '参展商',
    'buyers': '采购商',        # 2026-12-10 严口径停用，不计入标签
    'with_exhibits': '随展团展品',  # 2026-12-10 严口径停用，不计入标签
    'no_record': '无记录',     # 2026-12-10 严口径停用，不计入标签
}


def norm(value):
    """与 pool_catalog._norm_brand 保持同一口径，避免两处判定不一致。"""
    return ''.join(str(value or '').replace('×', 'x').split()).casefold()


def parts(value):
    return {norm(x) for x in re.split(r'[×xX/、]', str(value or '')) if x.strip()}


def _pin_value(text):
    """把目录页标注原文规范成「品上海（A册）」这类短标签。

    原文可能带补充说明（如「品上海（A 册，目录页全名…）」），只取 A册/B册/A/B册 部分。
    """
    s = str(text or '')
    if '品上海' not in s or '未标' in s:
        # 「未标「品上海」，联网核实后补入」这类是否定句，不能当成已标注。
        return EMPTY
    m = re.search(r'品上海\s*[（(]?\s*([AB]+(?:\s*/\s*[AB]+)?\s*册)', s)
    scope = re.sub(r'\s+', '', m.group(1)) if m else ''
    return '品上海（%s）' % scope if scope else '品上海'


@lru_cache(maxsize=1)
def _sources():
    sh = json.loads(SHANGHAI_JSON.read_text(encoding='utf-8'))
    expo = json.loads(EXPO_JSON.read_text(encoding='utf-8'))

    shanghai = {}
    for item in sh.get('brands') or []:
        value = {'is_shanghai': True, 'catalog_tag': str(item.get('catalog_tag') or '')}
        for name in [item.get('name')] + list(item.get('alias') or []):
            if norm(name):
                shanghai[norm(name)] = value
    excluded = set()
    for item in sh.get('excluded') or []:
        for name in [item.get('name')] + list(item.get('alias') or []):
            if norm(name):
                excluded.add(norm(name))

    pin_from_json = {}
    for name, value in shanghai.items():
        pin_from_json[name] = _pin_value(value['catalog_tag'])

    # 专项表是「目录页标注」的事实源；xlsx 不可读时退回 json，不让目录生成整体失败。
    pin_from_xlsx = {}
    try:
        from openpyxl import load_workbook
        wb = load_workbook(SPECIAL_XLSX, read_only=True, data_only=True)
        try:
            ws = wb['上海品牌']
            rows = ws.iter_rows(values_only=True)
            header = [str(x or '').strip() for x in next(rows)]
            brand_i = header.index('品牌')
            tag_i = header.index('目录页标注')
            name_i = header.index('类型') if '类型' in header else None
            alias_i = header.index('备注') if '备注' in header else None
            for row in rows:
                brand = str(row[brand_i] or '').strip() if brand_i < len(row) else ''
                if not brand:
                    continue
                tag = _pin_value(row[tag_i] if tag_i < len(row) else '')
                for name in [brand]:
                    pin_from_xlsx[norm(name)] = tag
                # 专项表备注里列出的别名（如「上海牌咖啡…」），与 json 的 alias 同源。
                note = str(row[alias_i] or '') if alias_i is not None and alias_i < len(row) else ''
                for alias in re.findall(r'别名[「"]([^」"]+)[」"]', note):
                    pin_from_xlsx[norm(alias)] = tag
                _ = name_i  # 类型列仅作资料留档，不参与打标
        finally:
            wb.close()
    except Exception:
        pin_from_xlsx = {}

    pin = dict(pin_from_json)
    pin.update(pin_from_xlsx)

    expo = {role: {norm(x.get('name')) for x in expo.get(key) or []}
            for key, role in EXPO_ROLE.items()}
    return {'shanghai': shanghai, 'excluded': excluded, 'pin': pin, 'expo': expo}


def tags_for_brand(brand):
    """给单个品牌字段（可含联名）打三个标签，返回 {field: value}。"""
    src = _sources()
    keys = parts(brand)
    hit = keys & set(src['shanghai'])
    excluded = keys & src['excluded']
    if hit:
        shanghai_tag = '是'
    elif excluded:
        shanghai_tag = '否'
    else:
        shanghai_tag = EMPTY

    pin_values = []
    for key in keys:
        value = src['pin'].get(key)
        if value and value != EMPTY:
            pin_values.append(value)
    if pin_values:
        pin_values = sorted(set(pin_values), key=lambda x: (x != '品上海（A/B册）', x))
        pin_tag = pin_values[0] if len(pin_values) == 1 else '、'.join(pin_values)
    else:
        pin_tag = EMPTY

    expo_tag = EMPTY
    # 2026-12-10 严口径：仅「参展商」计入进博会背景；采购商/随展团展品/无记录一律打 /。
    # 整串精确判定不变（联名款不继承成分品牌身份）；
    # （上海品牌/品上海仍走上面的 keys 拆段逻辑，两处口径刻意分开。）
    whole = norm(brand)
    expo_tag = '参展商' if whole in src['expo']['参展商'] else EMPTY
    return {'shanghai_brand': shanghai_tag, 'pinshanghai': pin_tag, 'expo_brand': expo_tag}


def tags_for_row(row):
    """兼容产品池（品牌）与目录记录（brand）两种键名。"""
    return tags_for_brand(row.get('品牌') or row.get('brand') or '')


def describe():
    """给说明页/自检用：三标签的当前资料覆盖量。"""
    src = _sources()
    sh = json.loads(SHANGHAI_JSON.read_text(encoding='utf-8'))
    return {
        '上海品牌数': len(sh.get('brands') or []),
        '上海品牌写法数': len({k for k, v in src['shanghai'].items() if v['is_shanghai']}),
        '品上海写法数': len([v for v in src['pin'].values() if v != EMPTY]),
        '进博会登记数': len(src['expo']['参展商']),  # 2026-12-10 严口径：仅参展商计入
        '已核查无参展记录': len(src['expo']['无记录']),  # 保留 4，但不计入标签
        '已核查外地品牌': len(src['excluded']),
    }


if __name__ == '__main__':
    print(json.dumps(describe(), ensure_ascii=False, indent=2))
    for sample in ('上海牌', '光明满元气牛肉黑猪肉', '纽仕兰', '官栈×国药', '卡慕', '立家', '某白牌'):
        print(sample, json.dumps(tags_for_brand(sample), ensure_ascii=False))
