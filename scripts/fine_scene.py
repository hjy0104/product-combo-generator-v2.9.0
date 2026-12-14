"""细粒度场景标签：把 30 个场景模板反向打回主选品目录。

口径（2026-12-12）：
- 原 `scene_tags` / `primary_scene` 是簇级粗标签，继续承担场景簇判定，禁止改写。
- 新字段 `fine_scene_tags` / `fine_primary_scene` 只做检索加速，不改价格、状态、性质族、品类、簇判定。
- 标签名直接取 `assets/scenarios.preset.json` 的 scenarios[].name，顺序与模板顺序一致。
- 某商品命中某场景任一槽位条件即打该场景标签；这是「可参与该场景」标记，不是「整套装能成」承诺。
"""
from __future__ import annotations

import argparse
import json
import shutil
from collections import Counter
from datetime import datetime
from pathlib import Path

SKILL = Path(__file__).resolve().parents[1]
DEFAULT_CATALOG = SKILL / 'assets' / 'catalog' / 'pool_catalog.json'
DEFAULT_PRESET = SKILL / 'assets' / 'scenarios.preset.json'
DEFAULT_XLSX = SKILL / 'assets' / 'catalog' / '主选品目录（2026-12-06品牌标签版）.xlsx'
TAG_VERSION = '2026-12-12.1'

OPS = ['<=', '>=', '!=', '不含', '=', '<', '>', '含', '在']
FIELD_MAP = {
    '产品分类': 'product_category',
    '大类': 'original_class',
    '品名': 'name',
    '品牌': 'brand',
    '主场景标签': 'primary_scene',
    '场景标签': 'scene_tags',
}
CATEGORY_ALIASES = {
    '熟肉制品': ['肉制品卤味', '腊味腌腊'],
    '肉及肉制品': ['肉制品卤味', '腊味腌腊'],
    '肉制品': ['肉制品卤味', '腊味腌腊'],
    '饮料': ['饮料果汁'],
    '糖果': ['糖果巧克力'],
    '巧克力': ['糖果巧克力'],
    '乳制品': ['牛奶乳品'],
    '鲜鸡蛋': ['蛋品'],
    '谷物加工制品': ['杂粮谷物', '大米', '面粉挂面'],
    '谷物加工品': ['杂粮谷物', '大米', '面粉挂面'],
    '坚果': ['坚果炒货'],
    '干制水果': ['蜜饯果干'],
    '茶': ['茶叶花草茶'],
    '咖啡': ['咖啡'],
    '滋补': ['滋补养生'],
    '水产': ['水产海味', '山珍海味礼盒'],
    '冲调': ['冲调粥羹'],
    '调味': ['调味品', '粮油调味礼盒'],
    '菌菇': ['菌菇山珍'],
    '杂粮': ['杂粮谷物'],
    '糕点': ['糕点饼干'],
}
NAME_ALIASES = {
    '玉米': ['杂粮谷物'],
    '杂粮': ['杂粮谷物'],
    '坚果': ['坚果炒货'],
    '蜜饯': ['蜜饯果干'],
    '果干': ['蜜饯果干'],
    '鸡蛋': ['蛋品'],
    '咖啡': ['咖啡'],
    '蜂蜜': ['糖蜂蜜'],
}
# 30 个模板未显式覆盖的少数品类，给确定性兜底标签，保证目录每条都有新标签。
# 只做检索加速，不改变簇判定与任何硬门槛。
FALLBACK_CATEGORY_TAGS = {
    '水果生鲜': ['应季时令', '中秋团圆'],
    '蔬菜酱菜': ['厨房刚需', '火锅家宴'],
    '豆制品': ['早餐主食', '火锅家宴'],
    '面粉/挂面': ['早餐主食', '厨房刚需'],
    '品类:农副食品': ['年货待客', '走亲访友'],
}


def load_preset(path: str | Path = DEFAULT_PRESET) -> dict:
    return json.loads(Path(path).read_text(encoding='utf-8'))


def load_catalog(path: str | Path = DEFAULT_CATALOG) -> dict:
    return json.loads(Path(path).read_text(encoding='utf-8'))


def parse_clause(clause: str) -> tuple[str, str, str]:
    text = str(clause or '').strip()
    for op in OPS:
        pos = text.find(op)
        if pos > 0:
            return text[:pos].strip(), op, text[pos + len(op):].strip()
    raise ValueError('无法解析场景槽位条件：%s' % clause)


def _text(value) -> str:
    return '' if value is None else str(value).replace('\n', '').strip()


def _split_values(value: str) -> list[str]:
    return [x.strip() for x in str(value or '').replace('，', ',').split(',') if x.strip()]


def _category_alias_hit(rec: dict, token: str) -> bool:
    cat = _text(rec.get('product_category'))
    if token and token in cat:
        return True
    return any(alias in cat for alias in CATEGORY_ALIASES.get(token, []))


def _name_alias_hit(rec: dict, token: str) -> bool:
    return any(alias in _text(rec.get('product_category'))
               for alias in NAME_ALIASES.get(token, []))


def match_clause(rec: dict, clause: str) -> bool:
    field, op, val = parse_clause(clause)
    raw = rec.get(FIELD_MAP.get(field, field))
    text = _text(raw)
    if op == '=':
        return text == val
    if op == '!=':
        return text != val
    if op == '含':
        if val in text:
            return True
        if field in ('产品分类', '大类'):
            return _category_alias_hit(rec, val)
        if field == '品名':
            return _name_alias_hit(rec, val)
        return False
    if op == '不含':
        return val not in text
    if op == '在':
        return text in _split_values(val)
    if op == '<=':
        try:
            return float(text or 0) <= float(val)
        except ValueError:
            return False
    if op == '>=':
        try:
            return float(text or 0) >= float(val)
        except ValueError:
            return False
    if op == '<':
        try:
            return float(text or 0) < float(val)
        except ValueError:
            return False
    if op == '>':
        try:
            return float(text or 0) > float(val)
        except ValueError:
            return False
    return False


def scenario_clauses(scenario: dict) -> list[str]:
    out: list[str] = []
    for slot in scenario.get('slots') or []:
        out.extend(slot.get('any') or [])
    return out


def tags_for_record(rec: dict, preset: dict | None = None) -> list[str]:
    preset = preset or load_preset()
    names = {str(s.get('name') or '').strip() for s in preset.get('scenarios') or []}
    tags = []
    for scenario in preset.get('scenarios') or []:
        clauses = scenario_clauses(scenario)
        if clauses and any(match_clause(rec, c) for c in clauses):
            tags.append(str(scenario.get('name') or '').strip())
    tags = [t for t in tags if t]
    if not tags:
        cat = _text(rec.get('product_category'))
        for token, defaults in FALLBACK_CATEGORY_TAGS.items():
            if token in cat:
                tags.extend(t for t in defaults if t in names)
                break
    return tags


def apply_catalog(data: dict, preset: dict | None = None) -> dict:
    preset = preset or load_preset()
    names = [str(s.get('name') or '').strip() for s in preset.get('scenarios') or []]
    counts = Counter()
    tagged = 0
    for rec in data.get('records') or []:
        tags = tags_for_record(rec, preset)
        rec['fine_scene_tags'] = '、'.join(tags) if tags else '/'
        rec['fine_primary_scene'] = tags[0] if tags else '/'
        counts.update(tags)
        if tags:
            tagged += 1
    now = datetime.now().astimezone().isoformat(timespec='seconds')
    data['fine_scene_tags_version'] = TAG_VERSION
    data['fine_scene_preset'] = 'assets/scenarios.preset.json'
    data['fine_scene_tag_at'] = now
    return {
        'version': TAG_VERSION,
        'at': now,
        'records': len(data.get('records') or []),
        'tagged_records': tagged,
        'scenarios': len(names),
        'zero_scenarios': [n for n in names if counts.get(n, 0) == 0],
        'counts': {n: counts.get(n, 0) for n in names},
    }


def _backup(path: Path, stamp: str) -> Path | None:
    if not path.exists():
        return None
    bak = path.with_name(path.name + '.bak_细场景标签_' + stamp)
    shutil.copy2(path, bak)
    return bak


def _export_xlsx(data: dict, paths: list[Path]) -> list[str]:
    if not paths:
        return []
    import pool_catalog
    done = []
    for path in paths:
        path.parent.mkdir(parents=True, exist_ok=True)
        pool_catalog.export_xlsx(data, str(path))
        done.append(str(path))
    return done


def main() -> int:
    ap = argparse.ArgumentParser(description='给主选品目录打细粒度场景标签')
    ap.add_argument('--catalog', default=str(DEFAULT_CATALOG))
    ap.add_argument('--preset', default=str(DEFAULT_PRESET))
    ap.add_argument('--xlsx', action='append', default=None,
                    help='同步导出的工作簿；可重复传。默认导出技能内主选品目录表')
    ap.add_argument('--no-xlsx', action='store_true', help='只改 JSON，不导出工作簿')
    ap.add_argument('--report', default='')
    ap.add_argument('--dry-run', action='store_true', help='只统计，不写文件')
    args = ap.parse_args()

    catalog_path = Path(args.catalog)
    preset = load_preset(args.preset)
    data = load_catalog(catalog_path)
    report = apply_catalog(data, preset)

    xlsx_paths = ([Path(p) for p in args.xlsx] if args.xlsx is not None
                  else [DEFAULT_XLSX])
    if args.no_xlsx:
        xlsx_paths = []

    if not args.dry_run:
        stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        report['backups'] = [str(b) for p in [catalog_path] + xlsx_paths
                             if (b := _backup(p, stamp))]
        catalog_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
        report['xlsx'] = _export_xlsx(data, xlsx_paths)
    else:
        report['backups'] = []
        report['xlsx'] = []

    if args.report:
        rp = Path(args.report)
        rp.parent.mkdir(parents=True, exist_ok=True)
        rp.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')

    print('细粒度场景标签 %s：%d/%d 条命中，%d 个场景，零命中=%s'
          % (report['version'], report['tagged_records'], report['records'],
             report['scenarios'], report['zero_scenarios'] or '无'))
    for name, count in report['counts'].items():
        print('  %-18s %4d' % (name, count))
    if report['zero_scenarios']:
        return 2
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
