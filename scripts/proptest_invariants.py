# -*- coding: utf-8 -*-
"""把 SKILL.md 文档化的硬约束转成可执行的性质断言，在本地 build 产物上逐条验证。

定位：这是对「文档规则」与「已生成方案」之间的一致性检查（property test），
不是对 gen_combo.py 的形式化证明。它只证明「本次产物在枚举过的样例上满足性质」，
不能证明「所有可能输入都满足」——后者对任意 Python 程序不可判定。

用法：
    python scripts/proptest_invariants.py --work build
    python scripts/proptest_invariants.py --work build --out build/proptest.json
    python scripts/proptest_invariants.py --explain          # 打印不变量目录与出处
    python scripts/proptest_invariants.py --work build --strict   # 有 FAIL 则退出码 1

输入（只读，不修改任何产物）：
    <work>/combos.json            已生成方案（sets[].items[]）
    <work>/products_active.jsonl  活跃产品池（按 _pid 回查备注）
    assets/fixed.sets.brand.json  品牌锚点固定套定义
    assets/selection.json         选品口径（倍率硬门槛开关等）
    build/qc.json                 可选，流水线自带 QC 结论（交叉验证）

标准库实现，无第三方依赖。
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from collections import defaultdict
from pathlib import Path

SKILL_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_WORK = SKILL_ROOT / "build"

# 售罄排除：只用完整短语，不用「售完」这类子串——
# 说明：好想你每日缤纷枣 备注「（限量销售 售完即止）」不属于口径14售罄下架排除，
# 但 2026-12-16 起用户已点名「售完即止」单独做代码层硬排除（见 gen_combo.sellout_exclude
# 与 QC「用户点名禁售」项），两套排除独立：P05 只验口径14的4个完整短语。
SOLD_OUT_PHRASES = ("库存售罄后下架", "库存售完下架", "售罄后下架", "售完下架")

RATIO_MIN, RATIO_MAX = 1.2, 3.0

CATALOGUE = [
    ("P01", "场景簇隔离", "固定口径0：一套只服务一个场景，套内 item.cluster ⊆ 场景声明 clusters", "SKILL.md 18-19 / 732"),
    ("P02", "同性质去重", "固定口径10：同一方案内 nature 不重复（品名代表的大类也算）", "SKILL.md 20 / 927"),
    ("P03", "同档位品名唯一", "固定口径13：同一档位跨套 name 不重复（无兜底）", "SKILL.md 21 / 1019"),
    ("P04", "套内品牌唯一", "套内 brand 不重复（归一化后比较）", "SKILL.md 1214 去重口径"),
    ("P05", "售罄绝对排除", "固定口径14：备注含售罄下架完整短语的产品全局不用", "SKILL.md 22 / 1371"),
    ("P06", "固定套锚点", "品牌锚点固定套的锚点品牌必须在对应套内出现，不许顶替", "SKILL.md 1139 / fixed.sets.brand.json"),
    ("P07", "倍率区间", "单件倍率 1.2~3.0（配置关闭时记 SKIP，不记 FAIL）", "SKILL.md 28 / selection.json"),
    ("P08", "市场价门槛", "固定口径32：Σ市场价 ≥ 场景派生的 floor，固定套不豁免", "SKILL.md 31 / combos.meta"),
    ("P09", "合计自洽", "sum_k/sum_m 等于套内逐件求和，ratio = sum_m/sum_k", "SKILL.md 27 / combos.json"),
    ("P10", "结构完整", "每套有 no/items，每件有 pid/brand/name/role/k/m/nature/cluster", "references/schema.md"),
]


def norm(s) -> str:
    """归一化键：去空白/全角空格/换行，用于品牌品名去重比对。"""
    return re.sub(r"\s+", "", str(s or "")).replace("\u3000", "").lower()


def load_json(path: Path):
    with path.open(encoding="utf-8") as f:
        return json.load(f)


def load_pool(path: Path) -> dict:
    by_pid = {}
    if not path.exists():
        return by_pid
    with path.open(encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            try:
                r = json.loads(line)
            except json.JSONDecodeError:
                continue
            pid = r.get("_pid") or r.get("pid")
            if pid:
                by_pid[pid] = r
    return by_pid


class Result:
    def __init__(self, pid, title, desc, source):
        self.pid, self.title, self.desc, self.source = pid, title, desc, source
        self.status = "PASS"
        self.detail = ""
        self.examples = []

    def fail(self, detail, examples=None):
        self.status = "FAIL"
        self.detail = detail
        self.examples = examples or []
        return self

    def skip(self, detail):
        self.status = "SKIP"
        self.detail = detail
        return self

    def ok(self, detail):
        self.status = "PASS"
        self.detail = detail
        return self

    def as_dict(self):
        return {
            "id": self.pid, "title": self.title, "source": self.source,
            "status": self.status, "detail": self.detail,
            "counterexamples": self.examples[:20],
        }


def scenario_for(meta, idx):
    for sc in meta.get("scenarios", []):
        if sc.get("index") == idx:
            return sc
    return None


def anchor_brand_map() -> dict:
    """从 fixed.sets.brand.json 读 B0N -> 锚点品牌集合。"""
    p = SKILL_ROOT / "assets" / "fixed.sets.brand.json"
    out = {}
    if not p.exists():
        return out
    for s in load_json(p).get("sets", []):
        brands = set()
        for clause in (s.get("anchor") or {}).get("match", []):
            m = re.match(r"\s*品牌\s*=\s*(.+?)\s*$", clause)
            if m:
                brands.add(norm(m.group(1)))
        if brands:
            out[s.get("id")] = brands
    return out


def ratio_hard_enabled(meta) -> bool:
    """selection.json 自 2026-12-11 起 item_ratio.enabled=false；rules 可显式恢复。"""
    p = SKILL_ROOT / "assets" / "selection.json"
    try:
        enabled = bool(load_json(p).get("item_ratio", {}).get("enabled", False))
    except Exception:
        enabled = False
    # combos.meta 里显式 ratio_min>0 视为本次恢复了硬门槛
    return enabled or float(meta.get("ratio_min") or 0) > 0


def check_all(work: Path) -> dict:
    combos_path = work / "combos.json"
    if not combos_path.exists():
        raise SystemExit(f"缺少 {combos_path}，先跑 run_pipeline.py 生成产物")
    data = load_json(combos_path)
    meta, sets = data.get("meta", {}), data.get("sets", [])
    pool = load_pool(work / "products_active.jsonl")
    anchors = anchor_brand_map()
    results = []

    # P01 场景簇隔离
    r = Result("P01", *CATALOGUE[0][1:])
    bad = []
    for s in sets:
        sc = scenario_for(meta, s.get("scene_index"))
        allowed = set(sc.get("clusters") or []) if sc else set()
        for it in s.get("items", []):
            if allowed and it.get("cluster") not in allowed:
                bad.append({"set": s.get("no"), "item": it.get("name"),
                            "cluster": it.get("cluster"), "allowed": sorted(allowed)})
    results.append(r.fail(f"{len(bad)} 件越簇", bad) if bad else r.ok(f"{len(sets)} 套全部落在声明簇内"))

    # P02 同性质去重
    r = Result("P02", *CATALOGUE[1][1:])
    bad = []
    for s in sets:
        seen = {}
        for it in s.get("items", []):
            n = it.get("nature")
            if n in seen:
                bad.append({"set": s.get("no"), "nature": n,
                            "items": [seen[n], it.get("name")]})
            else:
                seen[n] = it.get("name")
    results.append(r.fail(f"{len(bad)} 套存在同性质重复", bad) if bad else r.ok(f"{len(sets)} 套套内性质均不重复"))

    # P03 同档位品名唯一
    r = Result("P03", *CATALOGUE[2][1:])
    by_tier = defaultdict(list)
    for s in sets:
        for it in s.get("items", []):
            by_tier[str(s.get("tier"))].append((norm(it.get("name")), it.get("name"), s.get("no")))
    bad = []
    for tier, names in by_tier.items():
        m = defaultdict(list)
        for key, raw, no in names:
            m[key].append({"name": raw, "set": no})
        for key, hits in m.items():
            if len(hits) > 1:
                bad.append({"tier": tier, "hits": hits})
    results.append(r.fail(f"{len(bad)} 个品名在同档位跨套重复", bad) if bad else r.ok(f"{len(by_tier)} 个档位内品名均唯一"))

    # P04 套内品牌唯一
    r = Result("P04", *CATALOGUE[3][1:])
    bad = []
    for s in sets:
        seen = {}
        for it in s.get("items", []):
            b = norm(it.get("brand"))
            if b in seen:
                bad.append({"set": s.get("no"), "brand": it.get("brand"),
                            "items": [seen[b], it.get("name")]})
            else:
                seen[b] = it.get("name")
    results.append(r.fail(f"{len(bad)} 套存在同品牌重复", bad) if bad else r.ok(f"{len(sets)} 套套内品牌均不重复"))

    # P05 售罄绝对排除（按 _pid 回查备注，使用完整短语）
    r = Result("P05", *CATALOGUE[4][1:])
    bad = []
    checked = 0
    for s in sets:
        for it in s.get("items", []):
            rec = pool.get(it.get("pid"))
            if not rec:
                continue
            checked += 1
            note = str(rec.get("备注") or "")
            hit = [p for p in SOLD_OUT_PHRASES if p in note]
            if hit:
                bad.append({"set": s.get("no"), "pid": it.get("pid"),
                            "name": it.get("name"), "phrases": hit, "note": note})
    detail = f"回查 {checked} 件" if not bad else f"回查 {checked} 件，{len(bad)} 件命中排除短语"
    results.append(r.fail(detail, bad) if bad else r.ok(detail + "，0 件命中售罄下架短语"))

    # P06 固定套锚点
    r = Result("P06", *CATALOGUE[5][1:])
    bad = []
    checked = 0
    for s in sets:
        fid = s.get("fixed_id")
        if not fid or fid not in anchors:
            continue
        if not s.get("fixed"):
            continue
        checked += 1
        got = {norm(it.get("brand")) for it in s.get("items", [])}
        want = anchors[fid]
        if not (got & want):
            bad.append({"set": s.get("no"), "fixed_id": fid,
                        "want": sorted(want), "got": sorted(got)})
    results.append(r.fail(f"{len(bad)} 套缺锚点品牌", bad) if bad else r.ok(f"{checked} 套品牌锚点均命中"))

    # P07 倍率区间（配置关则 SKIP）
    r = Result("P07", *CATALOGUE[6][1:])
    vals = [it.get("ratio") for s in sets for it in s.get("items", []) if it.get("ratio") is not None]
    if not ratio_hard_enabled(meta):
        r.skip("item_ratio.enabled=false（2026-12-11 起倍率仅展示不做硬门槛）；"
               f"但 {len(vals)} 件展示倍率实测 min={min(vals) if vals else '-'} max={max(vals) if vals else '-'}")
        if vals and (min(vals) < RATIO_MIN or max(vals) > RATIO_MAX):
            r.detail += "，注意：实测仍有越界值"
    else:
        bad = [{"set": s.get("no"), "name": it.get("name"), "ratio": it.get("ratio")}
               for s in sets for it in s.get("items", [])
               if it.get("ratio") is not None and not (RATIO_MIN <= it["ratio"] <= RATIO_MAX)]
        results.append(r.fail(f"{len(bad)} 件倍率越界", bad) if bad else r.ok(f"{len(vals)} 件倍率均在 1.2~3.0"))
    if r not in results:
        results.append(r)

    # P08 市场价门槛
    r = Result("P08", *CATALOGUE[7][1:])
    bad = []
    checked = 0
    for s in sets:
        sc = scenario_for(meta, s.get("scene_index"))
        mt = (sc or {}).get("market_sum_tier") or {}
        if not mt.get("enabled"):
            continue
        checked += 1
        floor = float(mt.get("effective") or mt.get("floor") or 0)
        if float(s.get("sum_m") or 0) + 1e-6 < floor:
            bad.append({"set": s.get("no"), "sum_m": s.get("sum_m"),
                        "floor": floor, "fixed": s.get("fixed")})
    results.append(r.fail(f"{len(bad)} 套未过市场价门槛（含固定套）", bad)
                   if bad else r.ok(f"{checked} 套 Σ市场价均 ≥ 派生下限"))

    # P09 合计自洽
    r = Result("P09", *CATALOGUE[8][1:])
    bad = []
    for s in sets:
        items = s.get("items", [])
        mk = round(sum(float(i.get("k") or 0) for i in items), 2)
        mm = round(sum(float(i.get("m") or 0) for i in items), 2)
        sk, sm = float(s.get("sum_k") or 0), float(s.get("sum_m") or 0)
        ratio = round(sm / sk, 4) if sk else None
        if abs(mk - sk) > 0.01 or abs(mm - sm) > 0.01 or (ratio is not None and abs(ratio - float(s.get("ratio") or 0)) > 0.002):
            bad.append({"set": s.get("no"), "sum_k": sk, "calc_k": mk,
                        "sum_m": sm, "calc_m": mm, "ratio": s.get("ratio"), "calc_ratio": ratio})
    results.append(r.fail(f"{len(bad)} 套合计不自洽", bad) if bad else r.ok(f"{len(sets)} 套合计逐件复算一致"))

    # P10 结构完整
    r = Result("P10", *CATALOGUE[9][1:])
    need = ("pid", "brand", "name", "role", "k", "m", "nature", "cluster")
    bad = []
    for s in sets:
        if not s.get("no") or not s.get("items"):
            bad.append({"set": s.get("no"), "issue": "缺 no 或 items"})
            continue
        for it in s["items"]:
            miss = [k for k in need if k not in it or it[k] in (None, "")]
            if miss:
                bad.append({"set": s.get("no"), "item": it.get("name"), "missing": miss})
    results.append(r.fail(f"{len(bad)} 处结构缺失", bad) if bad else r.ok(f"{len(sets)} 套字段完整"))

    # 交叉验证流水线 QC
    qc_path = work / "qc.json"
    qc_cross = None
    if qc_path.exists():
        try:
            qc = load_json(qc_path)
            qc_cross = {"pipeline_pass": qc.get("pass"),
                        "failures": qc.get("failures", []),
                        "property_fails": [x["id"] for x in results if x.status == "FAIL"]}
        except Exception as e:
            qc_cross = {"error": str(e)}

    fails = [x for x in results if x.status == "FAIL"]
    return {
        "work": str(work),
        "sets": len(sets),
        "items": sum(len(s.get("items", [])) for s in sets),
        "results": [x.as_dict() for x in results],
        "summary": {
            "PASS": sum(x.status == "PASS" for x in results),
            "FAIL": len(fails),
            "SKIP": sum(x.status == "SKIP" for x in results),
        },
        "qc_cross_check": qc_cross,
        "scope_note": "有限验证：仅覆盖本次 build 产物；不构成对 gen_combo.py 的形式化证明。",
    }


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--work", type=Path, default=DEFAULT_WORK, help="build 产物目录（默认 <skill>/build）")
    ap.add_argument("--out", type=Path, help="把结果写成 JSON")
    ap.add_argument("--explain", action="store_true", help="打印不变量目录与出处后退出")
    ap.add_argument("--strict", action="store_true", help="出现 FAIL 时退出码 1")
    args = ap.parse_args()

    if args.explain:
        print("不变量目录（文档出处）——性质测试 = 有限验证，非形式化证明：")
        for pid, title, desc, src in CATALOGUE:
            print(f"  {pid} {title}\n     {desc}\n     出处: {src}")
        return 0

    report = check_all(args.work.resolve())
    print(f"产物: {report['work']}  |  套数 {report['sets']}  件数 {report['items']}")
    for x in report["results"]:
        flag = {"PASS": "[PASS]", "FAIL": "[FAIL]", "SKIP": "[SKIP]"}[x["status"]]
        print(f"{flag} {x['id']} {x['title']}: {x['detail']}")
        for c in x["counterexamples"][:5]:
            print("      ⤷ " + json.dumps(c, ensure_ascii=False))
    s = report["summary"]
    print(f"\n合计 PASS={s['PASS']} FAIL={s['FAIL']} SKIP={s['SKIP']}")
    print(report["scope_note"])
    if args.out:
        args.out.parent.mkdir(parents=True, exist_ok=True)
        args.out.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"已写入 {args.out}")
    return 1 if (args.strict and s["FAIL"]) else 0


if __name__ == "__main__":
    sys.exit(main())
