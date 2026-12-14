"""场景簇（scene cluster）判定。

用户 2026-11-24 的**最高优先级**规则：**一个方案只服务一个场景**。
米面粮油属于「厨房刚需」簇，坚果/糕点/肉休食/饮料属于「休闲待客」簇，
两者放进同一套方案就是拿两个场景的货拼一箱，卖给谁都不对。

判定顺序：
    产品：性质族（assets/nature.rules.json 的 23 族）查 natures → 大类关键词（class_contains）
          → 判不出返回 ''（不参与约束，只在汇报里点名）
    场景：rules 里显式 `clusters` → scene_map 关键词（按 map 顺序，先命中先用）
          → default_mode（默认 single：同一套里只能一个簇）

对外函数：load() / cluster_of() / annotate() / scene_clusters() / check() / label_of()
改口径只改 assets/scene.clusters.json，不改本文件逻辑。
"""

import json
import unicodedata
from pathlib import Path

CLUSTER_FILE = Path(__file__).resolve().parent.parent / 'assets' / 'scene.clusters.json'
_CACHE = {}


def _norm(v):
    """全角转半角 + 去空白：价册大类里有「焙、炒加工\\n坚果及果仁」这种换行写法。"""
    s = unicodedata.normalize('NFKC', str(v or ''))
    return ''.join(s.split())


def load(path=None):
    """读配置（带缓存）。文件缺失时返回空壳：簇判定全部落空 = 不约束，不会把任务跑崩。"""
    p = Path(path) if path else CLUSTER_FILE
    key = str(p)
    if key in _CACHE:
        return _CACHE[key]
    try:
        cfg = json.loads(p.read_text(encoding='utf-8'))
    except FileNotFoundError:
        cfg = {}
    clusters = []
    for c in cfg.get('clusters') or []:
        if not c.get('key'):
            continue
        clusters.append({'key': c['key'],
                         'label': c.get('label') or c['key'],
                         'natures': [str(x) for x in (c.get('natures') or []) if str(x)],
                         'class_contains': [str(x) for x in (c.get('class_contains') or []) if str(x)]})
    cfg['clusters'] = clusters
    cfg['_labels'] = {c['key']: c['label'] for c in clusters}
    cfg['_by_nature'] = {}
    for c in clusters:
        for n in c['natures']:
            cfg['_by_nature'].setdefault(n, c['key'])
    cfg.setdefault('enabled', True)
    cfg.setdefault('default_mode', 'single')
    _CACHE[key] = cfg
    return cfg


def keys(cfg=None):
    return [c['key'] for c in (cfg or load())['clusters']]


def label_of(key, cfg=None):
    cfg = cfg or load()
    return cfg['_labels'].get(key) or key or '未判定'


def _nature_of(row):
    """没跑过 nature_map.annotate 的行就地算一次（自查/QC 单款查询用）。"""
    try:
        import nature_map
        return nature_map.nature_of(row)[0]
    except Exception:
        return ''


def cluster_of(row, cfg=None):
    """返回 (cluster_key, source)。source ∈ 性质族 / 大类关键词 / 未判定。"""
    cfg = cfg or load()
    if row.get('_catalog_cluster'):
        return str(row['_catalog_cluster']), '主选品目录'
    fam = str(row.get('_nature') or '')
    if not fam and row.get('品名'):
        fam = _nature_of(row)
    if fam:
        k = cfg['_by_nature'].get(fam)
        if k:
            return k, '性质族'
    cls = _norm(row.get('大类'))
    if cls:
        for c in cfg['clusters']:
            for kw in c['class_contains']:
                if _norm(kw) and _norm(kw) in cls:
                    return c['key'], '大类关键词'
    return '', '未判定'


def annotate(rows, cfg=None):
    """给池内每行写 _cluster / _cluster_label / _cluster_src，返回统计。"""
    cfg = cfg or load()
    stat = {'total': 0, 'by_cluster': {}, 'unjudged': 0}
    for r in rows:
        stat['total'] += 1
        catalog_cluster = str(r.get('_catalog_cluster') or '')
        if catalog_cluster:
            k, src = catalog_cluster, '主选品目录'
        else:
            k, src = cluster_of(r, cfg)
        r['_cluster'] = k
        r['_cluster_src'] = src
        r['_cluster_label'] = cfg['_labels'].get(k) or ''
        if k:
            stat['by_cluster'][k] = stat['by_cluster'].get(k, 0) + 1
        else:
            stat['unjudged'] += 1
    return stat


def scene_clusters(*texts, cfg=None):
    """按场景文字（名称/场合/卖点）判定允许的簇。

    返回 (keys 或 None, label, matched_key, why)。None = 没命中任何模板，
    由调用方按 default_mode 处理（默认 single = 一套内只能同簇）。
    """
    cfg = cfg or load()
    blob = ' '.join(str(t or '') for t in texts)
    if not blob.strip():
        return None, '', '', ''
    blob = unicodedata.normalize('NFKC', blob)
    for rule in cfg.get('scene_map') or []:
        for kw in rule.get('match') or []:
            if kw and unicodedata.normalize('NFKC', str(kw)) in blob:
                cl = [k for k in (rule.get('clusters') or []) if k in cfg['_labels']]
                if cl:
                    return cl, rule.get('label') or rule.get('key') or '', kw, rule.get('why') or ''
    return None, '', '', ''


def check(items, allowed, mode='subset', cfg=None):
    """校验一套方案是否守簇。

    items   : [{'cluster':..., 'name':...}]（调用方自行从池里取）
    allowed : mode=subset 时允许的簇列表
    mode    : subset（必须都在 allowed 内）/ single（一套内只能一个簇）/ off（不判）
    返回 {'ok':bool, 'used':[keys], 'violations':[(cluster, name)], 'unknown':n}
    """
    cfg = cfg or load()
    mode = mode or 'subset'
    if mode == 'off':
        return {'ok': True, 'used': [], 'violations': [], 'unknown': 0, 'skipped': True}
    used, viol, unknown = [], [], 0
    allowed = [k for k in (allowed or []) if k]
    for it in items or []:
        k = str(it.get('cluster') or '')
        name = str(it.get('name') or '')[:24]
        if not k:
            unknown += 1
            continue
        if k not in used:
            used.append(k)
        if mode == 'subset':
            if k not in allowed:
                viol.append((k, name))
    if mode == 'single' and len(used) > 1:
        # 同簇以外的都算违规，点名到具体商品，方便直接改 rules
        base = used[0]
        for it in items or []:
            k = str(it.get('cluster') or '')
            if k and k != base:
                viol.append((k, str(it.get('name') or '')[:24]))
    return {'ok': not viol, 'used': used, 'violations': viol, 'unknown': unknown}


def modes(cfg=None):
    return ['subset', 'single', 'off']


def summary(cfg=None):
    """一行体检结论：几簇、每簇含哪些性质族。"""
    cfg = cfg or load()
    parts = ['%s（%d 族）' % (c['label'], len(c['natures'])) for c in cfg['clusters']]
    return '场景簇 %d 个：%s' % (len(cfg['clusters']), '；'.join(parts))


def main():
    import argparse
    ap = argparse.ArgumentParser(description='场景簇自查：看某个场景判定成哪几簇、某款产品归哪簇')
    ap.add_argument('--pool', default='', help='products.jsonl，给了就体检覆盖率')
    ap.add_argument('--name', nargs='*', default=[],
                    help='场景文字（可多个，如：年货待客 走亲访友），判定允许的簇')
    ap.add_argument('--prod', default='', help='产品品名，查它归哪簇')
    a = ap.parse_args()
    cfg = load()
    print(summary(cfg))
    if a.name:
        ks, label, hit, why = scene_clusters(*a.name, cfg=cfg)
        if ks:
            print('场景「%s」→ %s（命中模板 %s：「%s」）；%s'
                  % (' '.join(a.name), '＋'.join(label_of(k, cfg) for k in ks), label, hit, why))
        else:
            print('场景「%s」→ 未命中场景模板，按 default_mode=%s 执行（%s）'
                  % (' '.join(a.name), cfg.get('default_mode'),
                     '同一套里只能一个簇' if cfg.get('default_mode') != 'off' else '不做簇约束'))
    if a.prod:
        k, src = cluster_of({'品名': a.prod}, cfg)
        print('产品「%s」→ %s（来源：%s）' % (a.prod, label_of(k, cfg) if k else '未判定', src))
    if a.pool:
        rows = [json.loads(l) for l in open(a.pool, encoding='utf-8') if l.strip()]
        try:
            import nature_map
            nature_map.annotate(rows)
        except Exception as e:      # 没装/路径不对时簇判定会退到大类关键词
            print('  [warn] 性质族未装载（%s），本次按大类关键词判簇' % e)
        st = annotate(rows, cfg)
        top = '、'.join('%s %d' % (label_of(k, cfg), v)
                        for k, v in sorted(st['by_cluster'].items(), key=lambda x: -x[1]))
        print('池内 %d 款：%s%s' % (st['total'], top or '无',
                                 '；未判定 %d 款（不参与簇约束）' % st['unjudged']
                                 if st['unjudged'] else ''))


if __name__ == '__main__':
    main()
