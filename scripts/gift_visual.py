#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""礼品装「视觉判定」三级漏斗：把视觉试点结果复算成可追溯的准入清单。

红线：视觉只是「礼品装身份」维度的补充信号，绝不作为任何硬门槛的豁免通道。
本脚本只读视觉判定 json/jsonl 与主选品目录，只写 --out 指定的 json；
是否生效由 selection.json 的 gift_visual.mode 全局控制（2026-12-09 升 L1 默认 trial，全任务生效），
rules.other.gift_visual_mode 显式值优先，写 off 可本次关闭。

用法：
    python gift_visual.py --results gift_visual_results.json \
        --catalog assets/catalog/pool_catalog.json --out build/gift_visual.json --mode trial
"""
import argparse
import json
import sys
from pathlib import Path

GIFT_WORDS = ('礼盒', '礼袋', '提篮', '礼包', '福袋', '礼')
NEGATIVE_WORDS = ('散装', '袋装', '罐装', '瓶装', '单品', '散称', '裸装', '称重')
CONFIDENCE_RANK = {'high': 3, 'medium': 2, 'low': 1}
SELECTION_FILE = Path(__file__).resolve().parent.parent / 'assets' / 'selection.json'


def load_results(path):
    """读取视觉判定结果：json 数组 / 单个 json 对象（含 indent 多行）/ jsonl（每行一条）。"""
    text = Path(path).read_text(encoding='utf-8-sig').strip()
    if not text:
        return []
    # 整体优先：本脚本 --out 产出的是 indent 格式的多行 dict，不能只看第一行。
    # 整体解析失败（每行一条独立对象）才退回逐行 jsonl 解析。
    try:
        data = json.loads(text)
    except json.JSONDecodeError:
        pass
    else:
        if isinstance(data, list):
            return [x for x in data if isinstance(x, dict)]
        if isinstance(data, dict):
            # 本脚本 --out 产物是 {"records": [...]} 的多行 dict，复跑时取 records 当输入行。
            recs = data.get('records')
            if isinstance(recs, list):
                return [x for x in recs if isinstance(x, dict)]
            return [data]
    out = []
    for line in text.splitlines():
        if line.strip():
            item = json.loads(line)
            if isinstance(item, dict):
                out.append(item)
    return out


def load_catalog(path):
    """只读目录，返回 pid -> 目录记录；缺目录时仍可用视觉结果自带字段复算。"""
    if not path:
        return {}
    data = json.loads(Path(path).read_text(encoding='utf-8-sig'))
    recs = data.get('records') if isinstance(data, dict) else data
    return {str(r.get('pid')): r for r in (recs or []) if isinstance(r, dict) and r.get('pid')}


def load_config():
    """词表/置信度下限取 assets/selection.json 的 gift_visual 块，缺省用内置保守值。"""
    cfg = {'gift_words': list(GIFT_WORDS), 'negative_words': list(NEGATIVE_WORDS),
           'confidence_min': 'medium'}
    try:
        gv = (json.loads(SELECTION_FILE.read_text(encoding='utf-8')).get('gift_visual') or {})
    except (OSError, ValueError):
        gv = {}
    if isinstance(gv, dict):
        words = [str(x) for x in (gv.get('gift_words') or []) if str(x)]
        negs = [str(x) for x in (gv.get('negative_words') or []) if str(x)]
        if words:
            cfg['gift_words'] = words
        if negs:
            cfg['negative_words'] = negs
        if gv.get('confidence_min') in ('high', 'medium', 'low'):
            cfg['confidence_min'] = gv['confidence_min']
    return cfg


def get_gift_status(r, result_map, cfg):
    """三级漏斗。result_map 是 pid -> 目录记录；cfg 提供词表与置信度下限。

    顺序固定：文字肯定 > 文字一票否决 > 双信号准入 > 人工复核/不准入。
    硬门槛（倍率/白名单/售罄/簇/性质族/品名唯一/双标签）不在这里判定，也不被本函数豁免。
    """
    # 自产 --out 是已判定摘要（只留 status/is_gift，不含召回信号）：复跑时沿用既有结论，
    # 保证「同一清单喂给自己」计数不漂移；原始判定数据没有 status，仍走下面三级漏斗。
    prior = str(r.get('status') or '')
    if prior in ('文字肯定', '文字否决', '双信号准入', '人工复核', '不准入'):
        return prior, prior in ('文字肯定', '双信号准入')

    pid = str(r.get('pid') or '')
    cat = (result_map or {}).get(pid) or {}
    name = str(r.get('name') or cat.get('name') or '')
    gift_words = cfg.get('gift_words') or list(GIFT_WORDS)
    negative_words = cfg.get('negative_words') or list(NEGATIVE_WORDS)

    # 1. 文字肯定：视觉不介入
    if any(w in name for w in gift_words):
        return '文字肯定', True
    # 2. 文字一票否决：视觉不得推翻
    if any(w in name for w in negative_words) or r.get('text_negative_veto') is True:
        return '文字否决', False

    # 3. 中性存疑 + 双信号（字段召回 + 视觉肯定 + 置信度达标）
    recall = bool(r.get('recall_by_category'))
    visual = str(r.get('visual_gift') or '').strip()
    conf = str(r.get('visual_confidence') or 'low').strip().lower()
    need = CONFIDENCE_RANK.get(str(cfg.get('confidence_min') or 'medium').lower(), 2)
    if recall and visual == '是' and CONFIDENCE_RANK.get(conf, 0) >= need:
        return '双信号准入', True
    # 4. 其余存疑：有任一信号但不够硬 → 人工复核；完全无信号（或试点已标不准入）→ 不准入
    if str(r.get('admission') or '') == '不准入':
        return '不准入', False
    if recall or visual in ('是', '不确定'):
        return '人工复核', False
    return '不准入', False


def main(argv=None):
    ap = argparse.ArgumentParser(description='礼品装视觉判定三级漏斗（只读输入，只写 --out）')
    ap.add_argument('--results', required=True, help='视觉判定 jsonl/json')
    ap.add_argument('--catalog', default='', help='pool_catalog.json（可选，仅用于回退品名/sha1）')
    ap.add_argument('--out', required=True, help='输出 json 路径')
    ap.add_argument('--mode', choices=('trial', 'off'), default='off',
                    help='清单模式；是否接入由 selection.json gift_visual.mode 决定（默认 trial），'
                         'rules.other.gift_visual_mode 显式值可覆盖')
    args = ap.parse_args(argv)

    rows = load_results(args.results)
    result_map = load_catalog(args.catalog)
    cfg = load_config()
    counts = {'文字肯定': 0, '文字否决': 0, '双信号准入': 0, '人工复核': 0, '不准入': 0}
    admit_pids, review_pids, records = [], [], []
    for r in rows:
        pid = str(r.get('pid') or '')
        status, is_gift = get_gift_status(r, result_map, cfg)
        cat = (result_map.get(pid) or {})
        counts[status] = counts.get(status, 0) + 1
        if is_gift:
            admit_pids.append(pid)
        if status == '人工复核':
            review_pids.append(pid)
        records.append({
            'pid': pid,
            'name': str(r.get('name') or cat.get('name') or ''),
            'pic_sha1': str(r.get('pic_sha1') or ''),
            'status': status,
            'is_gift': is_gift,
            'visual_gift': str(r.get('visual_gift') or ''),
            'visual_basis': str(r.get('visual_basis') or ''),
            'visual_confidence': str(r.get('visual_confidence') or ''),
        })

    out = {'mode': args.mode, 'config': cfg, 'counts': counts,
           'admit_pids': admit_pids, 'review_pids': review_pids, 'records': records}
    dest = Path(args.out)
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_text(json.dumps(out, ensure_ascii=False, indent=1), encoding='utf-8')

    print('礼品装视觉判定：共 %d 条（mode=%s）' % (len(rows), args.mode))
    for k in ('文字肯定', '文字否决', '双信号准入', '人工复核', '不准入'):
        print('  %s %d 件' % (k, counts.get(k, 0)))
    print('  双信号准入 %d 件；人工复核 %d 件' % (len(admit_pids), len(review_pids)))
    if args.mode == 'off':
        print('  [提示] 本清单以 off 模式产出；是否接入由 selection.json 的 gift_visual.mode（默认 trial，全任务生效）决定，'
              'rules.other.gift_visual_mode 显式值可覆盖')
    print('  产出 -> %s' % dest)
    return 0


if __name__ == '__main__':
    sys.exit(main())
