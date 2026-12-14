"""产品性质族（nature family）判定。

用户 2026-11-22 的固定规则：**同一个方案里不要有同性质的产品**——不只是【大类】不同，
【品名】本身代表的大类也算。例：「国济堂 步步糕升燕窝阿胶礼盒300g」大类是营养保健食品，
但它是阿胶糕，和「上海牌如意礼盒（糕点）」放同一套里就是两样同性质的东西。

判定顺序（详见 assets/nature.rules.json 的「_怎么判」）：
    品名关键词（families 顺序，第一条命中即定）→ 大类查表（class_map）
    → 大类关键词兜底（class_contains）→ 大类原值（`品类:xxx`，等价于旧的同大类不重复）

对外只有四个函数：load() / nature_of() / annotate() / summary()。
"""

import json
import unicodedata
from pathlib import Path

NATURE_FILE = Path(__file__).resolve().parent.parent / 'assets' / 'nature.rules.json'
_CACHE = {}


def _norm(v):
    """全角转半角 + 去所有空白：价册大类里有「焙、炒加工\\n坚果及果仁」这种换行写法。"""
    s = unicodedata.normalize('NFKC', str(v or ''))
    return ''.join(s.split())


def load(path=None):
    """读配置（带缓存）。文件缺失时返回空壳：全部落到「大类原值」判定，不会把任务跑崩。"""
    p = Path(path) if path else NATURE_FILE
    key = str(p)
    if key in _CACHE:
        return _CACHE[key]
    try:
        cfg = json.loads(p.read_text(encoding='utf-8'))
    except FileNotFoundError:
        cfg = {}
    fams = []
    for f in cfg.get('families') or []:
        if not f.get('key'):
            continue
        fams.append({'key': f['key'],
                     'label': f.get('label') or f['key'],
                     'kw': [str(k) for k in (f.get('kw') or []) if str(k)],
                     'none': [str(k) for k in (f.get('none') or []) if str(k)]})
    cfg['families'] = fams
    cfg['_labels'] = {f['key']: f['label'] for f in fams}
    cfg['_class_map'] = {_norm(k): str(v) for k, v in (cfg.get('class_map') or {}).items()}
    cfg.setdefault('fallback_prefix', '品类:')
    _CACHE[key] = cfg
    return cfg


def nature_of(row, cfg=None):
    """返回 (family, source)。source ∈ 品名 / 大类 / 大类关键词 / 大类原值 / 未分类。"""
    cfg = cfg or load()
    name = str(row.get('品名') or '')
    if name:
        for f in cfg['families']:
            if any(k in name for k in f['none']):
                continue
            if any(k in name for k in f['kw']):
                return f['key'], '品名'
    cls = _norm(row.get('大类'))
    fam = cfg['_class_map'].get(cls)
    if fam:
        return fam, '大类'
    for kw, f2 in cfg.get('class_contains') or []:
        if kw and str(kw) in cls:
            return str(f2), '大类关键词'
    if cls:
        return cfg['fallback_prefix'] + cls, '大类原值'
    return '未分类', '未分类'


def label_of(family, cfg=None):
    """性质族的展示名（找不到就用 family 本身，如「品类:罐头」）。"""
    cfg = cfg or load()
    return (cfg.get('_labels') or {}).get(family, family)


def annotate(rows, cfg=None):
    """给每行写上 _nature / _nature_label / _nature_src，返回 {family: 件数}。原地修改。"""
    cfg = cfg or load()
    cnt = {}
    for r in rows:
        # 主选品目录已按品名+内配人工复核，正式选品以目录性质族为最高事实来源。
        catalog_fam = str(r.get('_catalog_nature') or '')
        if catalog_fam:
            fam, src = catalog_fam, '主选品目录'
            r['_nature_label'] = str(r.get('_catalog_nature_label') or label_of(fam, cfg))
        else:
            fam, src = nature_of(r, cfg)
            r['_nature_label'] = label_of(fam, cfg)
        r['_nature'] = fam
        r['_nature_src'] = src
        cnt[fam] = cnt.get(fam, 0) + 1
    return cnt


def summary(rows, cfg=None, top=0):
    """一个可打印的单行摘要：性质族 N 个 / 覆盖多少件 / 判不出的几件。"""
    cfg = cfg or load()
    cnt = annotate(rows, cfg)
    total = sum(cnt.values()) or 1
    unknown = sum(v for k, v in cnt.items() if k == '未分类')
    raw = sum(v for k, v in cnt.items() if str(k).startswith(cfg['fallback_prefix']))
    fams = len([k for k in cnt if not k == '未分类'])
    txt = (f'性质族 {fams} 个｜品名判定 {total - raw - unknown}/{total} 件'
           f'（大类兜底 {raw} 件、判不出 {unknown} 件）')
    if top:
        hot = sorted(cnt.items(), key=lambda x: -x[1])[:top]
        txt += '｜最大几族：' + '、'.join(f'{k} {v}' for k, v in hot)
    return txt, cnt


def _main():
    """自查用：python nature_map.py --pool build/products.jsonl [--name 关键词]

    打印性质族分布 + 品名判不出的行（落在大类原值上的），改关键词后拿它验覆盖率。
    """
    import argparse
    ap = argparse.ArgumentParser(description='产品性质族自查')
    ap.add_argument('--pool', help='products.jsonl；不给就只打印配置概况')
    ap.add_argument('--name', default='', help='按品名关键词抽查（可多次用逗号分隔）')
    ap.add_argument('--limit', type=int, default=20)
    a = ap.parse_args()
    cfg = load()
    print('配置：%s（%d 个性质族，v%s）'
          % (NATURE_FILE, len(cfg.get('families') or []), cfg.get('version')))
    if not a.pool:
        for f in cfg.get('families') or []:
            print('  %-8s %-18s %s' % (f['key'], f['label'], '、'.join(f['kw'][:8])))
        return
    rows = []
    with open(a.pool, encoding='utf-8') as fh:
        for line in fh:
            line = line.strip()
            if line:
                rows.append(json.loads(line))
    txt, cnt = summary(rows, cfg)
    print(txt)
    print('  ' + '、'.join('%s %d' % (k, v) for k, v in sorted(cnt.items(), key=lambda x: -x[1])))
    fb = sorted([(k, v) for k, v in cnt.items() if str(k).startswith(cfg['fallback_prefix'])],
                key=lambda x: -x[1])[:a.limit]
    if fb:
        print('  退回大类判定（品名没词可命，可考虑补关键词）：%s'
              % '、'.join('%s %d' % (k, v) for k, v in fb))
    for kw in [x.strip() for x in str(a.name or '').split(',') if x.strip()]:
        hit = [r for r in rows if kw in str(r.get('品名'))][:a.limit]
        print('  [抽查 %s] %d 条' % (kw, len(hit)))
        for r in hit:
            fam, src = nature_of(r, cfg)
            print('    %-6s %-10s | %s | %s' % (src, fam, r.get('大类'), str(r.get('品名'))[:44]))


if __name__ == '__main__':
    _main()
