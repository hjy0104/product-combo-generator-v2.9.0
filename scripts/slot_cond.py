# -*- coding: utf-8 -*-
"""品类槽位条件防呆（固定口径 39，2026-12-10）：通用自动纠正 + 死条件闸门。

问题背景：写在 rules 里的品类条件（产品分类/大类/性质族/内含性质族）用错字段名或
写法（如「产品分类 = 肉制品」而价册真实取值是「肉制品卤味」）会在全池 0 命中，
旧版只有一行 warn、槽位静默变空、少出套数却查不出原因。本模块把「本单手工修过」的
经验沉淀为技能级通用能力：

  * load_alias()                         读 assets/slot_alias.json（真实取值来自当前活跃池）
  * normalize_clause(clause, pool_rows)  单条 clause 归一化 → (新 clause, info or None)
  * normalize_rules(rules, pool_rows)    递归遍历 rules 全局所有 clause → (rules2, report)
  * CLI  --rules/--pool/--out/--report/--check/--dead-slot-guard

规范化范围：字段 {产品分类, 大类, 性质族, 内含性质族}，操作符 = / 含 / 在。
非品类字段、不含 / != / 比较符一律不碰。命中数以「未过滤的全活跃池」统计。

改写规则：
  '=' 0 命中 → 先降为 '含 同值'（若 >0 命中采用），否则查 alias → '含 canonical'
  '含' 0 命中 → 查 alias → '含 canonical'
  '在' 逐值处理：每个值先按 '=' 命中，否则 alias canonical；全死则整条死，部分死保留存活值

闸门：other.slot_cond_normalize 默认 true；other.dead_slot_guard 默认 'abort'
（可 warn / off），CLI --dead-slot-guard 覆盖。归一化后仍 0 命中的品类 clause：
abort → SystemExit(6) 并列 before→after / 字段名 / 建议真实取值；warn 打 [warn]；off 静默。
「大类 含 肉及肉制品」这类同族偏窄写法只 warn 建议补 熟肉/牛肉，不自动扩写
（防生鲜混进 snack）。
"""
import argparse
import copy
import json
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
ASSETS = HERE.parent / 'assets'
ALIAS_PATH = ASSETS / 'slot_alias.json'

CLAUSE_FIELDS = ('产品分类', '大类', '性质族', '内含性质族')
OPS = ['<=', '>=', '!=', '不含', '=', '<', '>', '含', '在']  # 与 gen_combo.OPS 同序
IN_SCOPE_OPS = ('=', '含', '在')
VALID_GUARDS = ('abort', 'warn', 'off')


# ---------------- 别名表 ----------------
def load_alias(path=None):
    """读 assets/slot_alias.json；缺文件/坏 JSON 返回空表，不阻塞流水线。"""
    p = Path(path) if path else ALIAS_PATH
    try:
        data = json.loads(p.read_text(encoding='utf-8'))
    except Exception:
        data = {}
    data.setdefault('aliases', {})
    data.setdefault('same_family', {})
    for f in CLAUSE_FIELDS:
        data['aliases'].setdefault(f, {})
    return data


def _top_values(pool_rows, field, n=5):
    """给死条件建议的真实取值（该字段在池内出现频次最高的 n 个）。"""
    from collections import Counter
    c = Counter()
    for r in pool_rows:
        v = str(r.get(field) or '').strip()
        if v:
            c[v] += 1
    return [k for k, _ in c.most_common(n)]


# ---------------- clause 解析/命中（与 gen_combo 同口径） ----------------
def parse_clause(clause):
    s = str(clause).strip()
    for op in OPS:
        pos = s.find(op)
        if pos > 0:
            return s[:pos].strip(), op, s[pos + len(op):].strip()
    raise ValueError('无法解析过滤条件: %r' % clause)


def _match(r, field, op, val):
    raw = r.get(field)
    s = '' if raw is None else str(raw).replace('\n', '').strip()
    if op == '=':
        return s == val
    if op == '含':
        return val in s
    if op == '在':
        return s in [x.strip() for x in val.replace('，', ',').split(',')]
    return False


def _hits(pool_rows, field, op, val):
    return sum(1 for r in pool_rows if _match(r, field, op, val))


def _info(**kw):
    d = {'changed': False, 'kind': '', 'hits_before': 0, 'hits_after': 0,
         'dead': False, 'suggest': [], 'dropped': []}
    d.update(kw)
    return d


# ---------------- 单条 clause 归一化 ----------------
def normalize_clause(clause, pool_rows, alias=None):
    """归一化一条品类 clause。返回 (新 clause, info)。
    info=None 表示非品类 clause / 不在规范化范围，调用方应保持原样。
    """
    if alias is None:
        alias = load_alias()
    try:
        field, op, val = parse_clause(clause)
    except (ValueError, TypeError):
        return clause, None
    if field not in CLAUSE_FIELDS or op not in IN_SCOPE_OPS:
        return clause, None

    h0 = _hits(pool_rows, field, op, val)
    amap = alias['aliases'].get(field) or {}
    before = str(clause).strip()

    if op in ('=', '含'):
        if h0 > 0:
            return before, _info(hits_before=h0, hits_after=h0)
        # '=' 先降为 '含 同值'
        if op == '=':
            hc = _hits(pool_rows, field, '含', val)
            if hc > 0:
                return ('%s 含 %s' % (field, val),
                        _info(changed=True, kind='eq->contains',
                              hits_before=h0, hits_after=hc))
        # alias → 含 canonical
        canon = amap.get(val)
        if canon:
            hc = _hits(pool_rows, field, '含', canon)
            if hc > 0:
                return ('%s 含 %s' % (field, canon),
                        _info(changed=True, kind='alias',
                              hits_before=h0, hits_after=hc))
        # 仍 0 命中 → 死条件
        return before, _info(hits_before=h0, hits_after=0, dead=True,
                             suggest=_top_values(pool_rows, field))

    # op == '在'：逐值处理
    vals = [x.strip() for x in val.replace('，', ',').split(',') if x.strip()]
    kept, dropped, changed = [], [], False
    for v in vals:
        hv = _hits(pool_rows, field, '=', v)
        if hv > 0:
            kept.append(v)
            continue
        canon = amap.get(v)
        if canon and _hits(pool_rows, field, '=', canon) > 0:
            kept.append(canon)
            changed = True
            continue
        dropped.append(v)
        changed = True
    h_after = _hits(pool_rows, field, '在', ','.join(kept)) if kept else 0
    if not kept:
        return before, _info(hits_before=h0, hits_after=0, dead=True,
                             suggest=_top_values(pool_rows, field))
    new = '%s 在 %s' % (field, ','.join(kept))
    return new, _info(changed=changed, kind='in-values', hits_before=h0,
                      hits_after=h_after, dropped=dropped)


# ---------------- 偏窄同族提示（只 warn，不扩写） ----------------
def _guard_exempt(path):
    """scope 探测型 clause（seasonal.groups[].scope 的 category_any/member_any/not_any）
    是「该品类是否出现」的 OR 备选——其中某条 0 命中属正常未触发，不是用户槽位死条件，
    不参与 abort/warn 闸门（但仍归一化、仍进报告，gen/qc 两边一致）。其余（用户 slot /
    锚点 / exclude / 固定套槽位）都是必须能命中的真实槽位条件，照常闸门处置。
    """
    return ('/scope/' in path) or ('/seasonal/groups/' in path)


def _narrow_check(clause, pool_rows, alias, path, info, report):
    try:
        field, op, val = parse_clause(clause)
    except (ValueError, TypeError):
        return
    if field != '大类' or op != '含' or info is None or info.get('dead'):
        return
    fam = (alias.get('same_family', {}).get('大类') or {}).get(val)
    if not fam:
        return
    siblings = [x for x in fam if x != val and _hits(pool_rows, '大类', '含', x) > 0]
    if siblings:
        report['narrow'].append({'path': path, 'clause': str(clause).strip(),
                                 'suggest': siblings})


# ---------------- rules 全局归一化 ----------------
def _iter_clause_slots(node, path=''):
    """递归产出 (容器, 索引, clause_str, path)，覆盖 rules 全局任意深度的 clause 列表。

    clause 都放在「字符串列表」里（match/any/exclude/anchor.match/固定套槽位…），
    不依赖具体键名，load_rules merge 进来的三份固定套资产同样覆盖。
    """
    if isinstance(node, dict):
        for k, v in node.items():
            yield from _iter_clause_slots(v, path + '/' + str(k))
    elif isinstance(node, list):
        for i, x in enumerate(node):
            if isinstance(x, str):
                # 只产出「看起来像品类 clause」的字符串，避免遍历说明文字
                try:
                    f, op, _ = parse_clause(x)
                except (ValueError, TypeError):
                    continue
                if f in CLAUSE_FIELDS and op in IN_SCOPE_OPS:
                    yield node, i, x, path + '[%d]' % i
            else:
                yield from _iter_clause_slots(x, path + '[%d]' % i)


def normalize_rules(rules, pool_rows, dead_guard=None, alias=None):
    """归一化 rules 全局所有品类 clause。返回 (rules2, report)。

    rules2 是深拷贝，原始 rules 不被改动。report 稳定可序列化（供 gen 落 meta、
    qc 复算比对）。dead_guard 覆盖 other.dead_slot_guard。
    """
    other = rules.get('other') or {}
    enabled = other.get('slot_cond_normalize', True) is not False
    guard = (dead_guard if dead_guard is not None
             else other.get('dead_slot_guard', 'abort'))
    guard = str(guard or 'abort').strip().lower()
    if guard not in VALID_GUARDS:
        guard = 'abort'
    if alias is None:
        alias = load_alias()
    rules2 = copy.deepcopy(rules)
    report = {'enabled': bool(enabled), 'guard': guard,
              'total_clauses': 0, 'changes': [], 'dead': [], 'narrow': [],
              'n_changed': 0, 'n_dead': 0}
    if not enabled:
        return rules2, report

    for container, idx, clause, path in list(_iter_clause_slots(rules2)):
        report['total_clauses'] += 1
        new, info = normalize_clause(clause, pool_rows, alias=alias)
        _narrow_check(clause, pool_rows, alias, path, info, report)
        if info.get('changed'):
            container[idx] = new
            report['changes'].append({'path': path, 'before': str(clause).strip(),
                                      'after': new, 'kind': info['kind'],
                                      'hits_before': info['hits_before'],
                                      'hits_after': info['hits_after']})
            report['n_changed'] += 1
        if info.get('dead'):
            report['dead'].append({'path': path, 'field': parse_clause(clause)[0],
                                   'before': str(clause).strip(), 'after': new,
                                   'suggest': info.get('suggest') or [],
                                   'scope_probe': _guard_exempt(path)})
    # n_dead 只数真正要闸门的死条件（scope 探测型不触发闸门）
    _gated_dead = [d for d in report['dead'] if not d.get('scope_probe')]
    report['n_dead'] = len(_gated_dead)
    report['n_scope_probe_dead'] = len(report['dead']) - len(_gated_dead)

    if _gated_dead:
        lines = []
        for d in _gated_dead:
            lines.append('  %s｜字段 %s｜%s → %s（仍 0 命中）｜建议真实取值: %s'
                         % (d['path'], d['field'], d['before'], d['after'],
                            ' / '.join(d['suggest']) or '(池中该字段无取值)'))
        head = ('[品类条件防呆] 归一化后仍有 %d 条槽位死条件（guard=%s；'
                '另有 %d 条 scope 探测型 0 命中不闸门）：'
                % (report['n_dead'], guard, report['n_scope_probe_dead']))
        if guard == 'abort':
            print(head, file=sys.stderr)
            for ln in lines:
                print(ln, file=sys.stderr)
            raise SystemExit(6)
        if guard == 'warn':
            print('[warn] ' + head)
            for ln in lines:
                print('[warn] ' + ln)
    return rules2, report


def report_fingerprint(report):
    """稳定指纹：gen 落 meta.slot_cond，QC 用同一函数复算比对（检查项 ⑲）。

    含说明页需要的全部展示字段（guard / 条数 / 逐条 before→after / 偏窄提示），
    gen 与 qc 都走同一份活跃池 + 同一版脚本，故两指纹必须逐字段相等。
    """
    return {
        'enabled': bool(report.get('enabled')),
        'guard': str(report.get('guard') or 'abort'),
        'total_clauses': int(report.get('total_clauses') or 0),
        'n_changed': int(report.get('n_changed') or 0),
        'changes': report.get('changes') or [],
        'n_dead': int(report.get('n_dead') or 0),
        'dead': report.get('dead') or [],
        'n_scope_probe_dead': int(report.get('n_scope_probe_dead') or 0),
        'narrow': report.get('narrow') or [],
    }


def load_pool(path):
    return [json.loads(l) for l in open(path, encoding='utf-8')]


def main():
    ap = argparse.ArgumentParser(description='品类槽位条件防呆：归一化 + 死条件闸门')
    ap.add_argument('--rules', required=True, help='原始 rules.json（不改动）')
    ap.add_argument('--pool', required=True, help='未过滤的全活跃池 products_active.jsonl')
    ap.add_argument('--out', default='', help='归一化后 rules 写出路径（--check 时不写）')
    ap.add_argument('--report', default='', help='归一化报告 JSON 写出路径')
    ap.add_argument('--check', action='store_true', help='只报告、不写文件')
    ap.add_argument('--dead-slot-guard', default='', choices=['', 'abort', 'warn', 'off'],
                    help='覆盖 rules.other.dead_slot_guard')
    args = ap.parse_args()

    rules = json.loads(Path(args.rules).read_text(encoding='utf-8'))
    pool_rows = load_pool(args.pool)
    rules2, report = normalize_rules(
        rules, pool_rows,
        dead_guard=(args.dead_slot_guard or None))

    print('[品类条件防呆] guard=%s｜扫描品类 clause %d 条｜自动纠正 %d 条｜'
          '剩余死条件 %d 条｜偏窄提示 %d 条%s'
          % (report['guard'], report['total_clauses'], report['n_changed'],
             report['n_dead'], len(report['narrow']),
             '（--check 只报告，不写文件）' if args.check else ''))
    for c in report['changes']:
        print('  · %s｜%s → %s（%s，%d→%d 命中）'
              % (c['path'], c['before'], c['after'], c['kind'],
                 c['hits_before'], c['hits_after']))
    for d in report['dead']:
        print('  [DEAD] %s｜字段 %s｜%s（建议: %s）'
              % (d['path'], d['field'], d['before'], ' / '.join(d['suggest']) or '-'))
    for n in report['narrow']:
        print('  [warn] 偏窄同族 %s｜%s｜建议补: %s（不自动扩写，防生鲜混 snack）'
              % (n['path'], n['clause'], ' / '.join(n['suggest'])))

    if not args.check:
        out = Path(args.out) if args.out else Path(args.rules).with_suffix('.normalized.json')
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(json.dumps(rules2, ensure_ascii=False, indent=2), encoding='utf-8')
        print('  写出归一化 rules：%s' % out)
        if args.report:
            rp = Path(args.report)
            rp.parent.mkdir(parents=True, exist_ok=True)
            rp.write_text(json.dumps(report, ensure_ascii=False, indent=1), encoding='utf-8')
            print('  写出报告：%s' % rp)


if __name__ == '__main__':
    main()
