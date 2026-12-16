#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""冻结回归门禁（golden guard）：把历史真样本冻结成可重复验证的基线。

设计取自 Nanolize 的「先冻结行为检查、再重写、确定性验证」思路，但不改写任何业务代码：
  - 输入（rules / pool / catalog）与期望输出都放在 assets/golden/ 内，自包含；
  - replay 类：用当前脚本对冻结输入重放，要求产物与冻结输出逐字节一致；
  - static_pair 类：对无法重放的历史样本，只做两份冻结产物逐字节对拍；
  - 输出 sha1、结构差异与 gen_combo.py 自身 sha1，便于定位是谁变了。

用法：
  python scripts/golden_guard.py                          # 跑全部用例
  python scripts/golden_guard.py --case off_zero_regression
  python scripts/golden_guard.py --list
  python scripts/golden_guard.py --update-baseline off_zero_regression
  python scripts/golden_guard.py --report build/golden_guard_report.json

退出码：0 全过；1 有用例失败；2 配置/环境错误。
注意：--update-baseline 会先把旧 expected 备份成 .bak_<时间戳> 再覆盖，只允许显式调用。
"""
import argparse
import hashlib
import json
import shutil
import subprocess
import sys
import tempfile
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
GOLDEN = ROOT / 'assets' / 'golden'
CASES = GOLDEN / 'cases.json'
GEN_COMBO = ROOT / 'scripts' / 'gen_combo.py'


def file_sha1(path: Path) -> str:
    h = hashlib.sha1()
    with path.open('rb') as f:
        for chunk in iter(lambda: f.read(1 << 20), b''):
            h.update(chunk)
    return h.hexdigest()


def load_json(path: Path):
    with path.open(encoding='utf-8') as f:
        return json.load(f)


def struct_sig(obj: dict) -> list:
    """方案级结构签名：套号 / 场景 / 每件的 pid、品牌、品名、成本、市场价。"""
    out = []
    for s in obj.get('sets', []):
        items = tuple(
            (i.get('pid'), i.get('brand'), i.get('name'), i.get('k'), i.get('m'))
            for i in s.get('items', [])
        )
        out.append((s.get('no'), s.get('name'), items))
    return out


def sig_diff(a: dict, b: dict, limit: int = 8) -> list:
    sa, sb = struct_sig(a), struct_sig(b)
    diffs = []
    if len(sa) != len(sb):
        diffs.append(f'套数 {len(sa)} -> {len(sb)}')
    for idx in range(min(len(sa), len(sb))):
        if sa[idx] == sb[idx]:
            continue
        na, nm = sa[idx][0], sb[idx][0]
        ia, ib = sa[idx][2], sb[idx][2]
        diffs.append(f'{na}/{nm}：件数 {len(ia)} -> {len(ib)}')
        for j in range(min(len(ia), len(ib))):
            if ia[j] != ib[j]:
                diffs.append(f'  第{j + 1}件 {ia[j]} -> {ib[j]}')
                break
        if len(diffs) >= limit:
            break
    return diffs[:limit]


def replay(case: dict, workdir: Path) -> dict:
    cmd = [sys.executable, str(GEN_COMBO),
           '--pool', str(GOLDEN / case['pool']),
           '--rules', str(GOLDEN / case['rules']),
           '--catalog', str(GOLDEN / case['catalog'])]
    if case.get('today'):
        cmd += ['--today', str(case['today'])]
    cmd += list(case.get('extra_args') or [])
    out = workdir / 'replay.json'
    cmd += ['--out', str(out)]
    proc = subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True,
                          encoding='utf-8', errors='replace', timeout=900)
    if proc.returncode != 0 or not out.exists():
        tail = (proc.stdout + '\n' + proc.stderr).strip().splitlines()[-12:]
        return {'ok': False, 'detail': f'gen_combo 退出码 {proc.returncode} 或未产出文件',
                'log_tail': tail, 'cmd': cmd}
    return {'ok': True, 'out': out, 'cmd': cmd}


def check_case(case: dict) -> dict:
    cid = case.get('id', '<missing>')
    res = {'id': cid, 'kind': case.get('kind'), 'desc': case.get('desc', ''),
           'gen_combo_sha1': file_sha1(GEN_COMBO) if GEN_COMBO.exists() else '-'}
    try:
        if case.get('kind') == 'static_pair':
            left, right = GOLDEN / case['left'], GOLDEN / case['right']
            res['sha1_left'], res['sha1_right'] = file_sha1(left), file_sha1(right)
            res['ok'] = res['sha1_left'] == res['sha1_right']
            res['detail'] = ('冻结对拍一致' if res['ok']
                             else f'冻结对拍不一致 {res["sha1_left"][:12]} -> {res["sha1_right"][:12]}')
            return res
        if case.get('kind') != 'replay':
            res.update(ok=False, detail=f'未知用例类型 {case.get("kind")}')
            return res

        expected = GOLDEN / case['expected']
        for key in ('rules', 'pool', 'catalog', 'expected'):
            p = GOLDEN / case[key]
            if not p.exists():
                res.update(ok=False, detail=f'冻结输入缺失 {p.name}')
                return res
        res['input_sha1'] = {k: file_sha1(GOLDEN / case[k]) for k in ('rules', 'pool', 'catalog')}
        res['sha1_expected'] = file_sha1(expected)
        with tempfile.TemporaryDirectory(prefix='golden_') as td:
            rp = replay(case, Path(td))
            if not rp['ok']:
                res.update(ok=False, detail=rp['detail'], log_tail=rp.get('log_tail', []))
                return res
            res['sha1_actual'] = file_sha1(rp['out'])
            res['ok'] = res['sha1_expected'] == res['sha1_actual']
            if res['ok']:
                res['detail'] = '重放逐字节一致'
            else:
                exp, act = load_json(expected), load_json(rp['out'])
                res['detail'] = f'输出漂移 {res["sha1_expected"][:12]} -> {res["sha1_actual"][:12]}'
                res['diff'] = sig_diff(exp, act)
        return res
    except Exception as exc:
        res.update(ok=False, detail=f'{type(exc).__name__}: {exc}')
        return res


def update_baseline(case: dict) -> int:
    if case.get('kind') != 'replay':
        print(f'[错误] 用例 {case.get("id")} 不是 replay，不能重建基线')
        return 2
    expected = GOLDEN / case['expected']
    old_sha = file_sha1(expected) if expected.exists() else '-'
    with tempfile.TemporaryDirectory(prefix='golden_upd_') as td:
        rp = replay(case, Path(td))
        if not rp['ok']:
            print(f'[失败] 重放未成功：{rp["detail"]}')
            for line in rp.get('log_tail', []):
                print('   ', line)
            return 1
        new_sha = file_sha1(rp['out'])
        if expected.exists():
            bak = expected.with_name(expected.name + '.bak_' + datetime.now().strftime('%Y%m%d_%H%M%S'))
            shutil.copy2(expected, bak)
            print(f'[备份] {bak.name}')
        shutil.copy2(rp['out'], expected)
    print(f'[重建] {expected.name}: {old_sha[:12]} -> {new_sha[:12]}')
    print('[提醒] 重建只代表「接受当前脚本行为为新基线」，不等于改动正确；请先人工复核差异。')
    return 0


def main() -> int:
    ap = argparse.ArgumentParser(description='冻结回归门禁')
    ap.add_argument('--case', action='append', help='只跑指定用例，可重复')
    ap.add_argument('--list', action='store_true', help='列出用例')
    ap.add_argument('--update-baseline', metavar='CASE_ID', help='显式重建某 replay 用例的期望输出')
    ap.add_argument('--report', help='JSON 报告路径')
    args = ap.parse_args()

    if not CASES.exists():
        print(f'[错误] 缺少 {CASES}')
        return 2
    cfg = load_json(CASES)
    cases = cfg.get('cases', [])
    if args.list:
        for c in cases:
            print(f'{c.get("id")}\t{c.get("kind")}\t{c.get("desc", "")}')
        return 0
    if args.update_baseline:
        hit = [c for c in cases if c.get('id') == args.update_baseline]
        if not hit:
            print(f'[错误] 找不到用例 {args.update_baseline}')
            return 2
        return update_baseline(hit[0])

    selected = [c for c in cases if not args.case or c.get('id') in args.case]
    if args.case and len(selected) != len(set(args.case)):
        print('[错误] 有 --case 指定的用例不存在')
        return 2
    results = [check_case(c) for c in selected]
    all_ok = all(r['ok'] for r in results) if results else False
    print(f'冻结回归门禁：{sum(1 for r in results if r["ok"])}/{len(results)} 通过')
    for r in results:
        flag = 'PASS' if r['ok'] else 'FAIL'
        print(f'  [{flag}] {r["id"]}（{r["kind"]}）：{r["detail"]}')
        for d in r.get('diff', []):
            print('      ', d)
        for line in r.get('log_tail', []):
            print('      ', line)
    if args.report:
        rp = Path(args.report)
        rp.parent.mkdir(parents=True, exist_ok=True)
        rp.write_text(json.dumps({'pass': all_ok, 'generated': datetime.now().isoformat(timespec='seconds'),
                                  'results': results}, ensure_ascii=False, indent=2), encoding='utf-8')
        print(f'  报告 -> {rp}')
    return 0 if all_ok else 1


if __name__ == '__main__':
    sys.exit(main())
