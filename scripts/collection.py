#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""藏书阁（collection）管理：收藏用户认可的优秀组合搭配结构，并在出方案时直接调用。

数据源：assets/collection.json（唯一事实来源）；人类可读清单：references/collection.md。

子命令：
  list                         列出所有收藏条目（id / 名称 / 场景 / 品类 / 槽位数）
  show <id>                    打印单条完整定义
  validate [--pool P] [--id X] 校验结构；给 --pool 时逐槽位回算候选数（防死槽）
  add --json E.json            新增一条收藏（自动分配 id），--dry-run 只看不写
  to-rules <id...>             把收藏条目转成 rules.json 的 category.scenarios 块

套用收藏条目出方案的固定动作：
  python scripts/collection.py list
  python scripts/collection.py validate --pool build/products.jsonl
  python scripts/collection.py to-rules C001 C002 --out build/collection_blocks.json
  # 再把 blocks 里的 scenarios 合进 rules.json（price 按本单预算覆盖），走 run_pipeline.py
"""
import argparse
import json
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
SKILL_DIR = HERE.parent
DEFAULT_COLLECTION = SKILL_DIR / "assets" / "collection.json"
MD_PATH = SKILL_DIR / "references" / "collection.md"

OPS = ["<=", ">=", "!=", "不含", "=", "<", ">", "含", "在"]


# ---------------- 读写 ----------------

def load_coll(path=None):
    p = Path(path) if path else DEFAULT_COLLECTION
    if not p.exists():
        raise SystemExit(f"[error] 找不到藏书阁文件: {p}")
    data = json.loads(p.read_text(encoding="utf-8"))
    data.setdefault("entries", [])
    return data, p


def save_coll(data, path):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def next_id(coll):
    nums = []
    for e in coll["entries"]:
        s = str(e.get("id") or "")
        if s.upper().startswith("C") and s[1:].isdigit():
            nums.append(int(s[1:]))
    return f"C{max(nums) + 1 if nums else 1:03d}"


# ---------------- 过滤表达式（与 gen_combo 同语义） ----------------

def _parse_clause(clause):
    s = str(clause).strip()
    if not s:
        raise ValueError("空条件")
    for op in OPS:
        pos = s.find(op)
        if pos > 0:
            field = s[:pos].strip()
            if not field:
                break
            return field, op, s[pos + len(op):].strip()
    raise ValueError(f"无法解析过滤条件: {clause!r}（形如「大类 = 大米」「品名 含 坚果」）")


def slot_rows(rows, slot):
    """按槽位条件过滤产品行：match 全部满足 + any 任一满足。"""
    if not rows:
        return []
    m = slot.get("match") or []
    a = slot.get("any") or []
    try:
        from gen_combo import match_all, match_clause  # 同目录，复用与流水线一致的口径
    except Exception:
        match_all = lambda r, cs: all(_simple_match(r, c) for c in cs)  # noqa: E731
        match_clause = _simple_match
    out = []
    for r in rows:
        if m and not match_all(r, m):
            continue
        if a and not any(match_clause(r, c) for c in a):
            continue
        out.append(r)
    return out


def _simple_match(r, clause):
    """gen_combo 不可用时的兜底（字符串/数值比较，够做候选体检）"""
    field, op, val = _parse_clause(clause)
    raw = r.get(field)
    num_fields = {"代发价", "集采价", "市场价", "京顺代发价", "倍率"}

    def _num(v):
        if v is None:
            return None
        if isinstance(v, (int, float)):
            return float(v)
        try:
            return float(str(v).replace("¥", "").replace("元", "").strip())
        except Exception:
            return None

    if field in num_fields:
        x, y = _num(raw), _num(val)
        if x is None or y is None:
            return False
        return {"<=": x <= y, ">=": x >= y, "<": x < y, ">": x > y,
                "=": abs(x - y) < 1e-9, "!=": abs(x - y) >= 1e-9}.get(op, False)
    s = "" if raw is None else str(raw).replace("\n", "").strip()
    if op == "=":
        return s == val
    if op == "!=":
        return s != val
    if op == "含":
        return val in s
    if op == "不含":
        return val not in s
    if op == "在":
        return s in [x.strip() for x in val.replace("，", ",").split(",")]
    return False


# ---------------- 校验 ----------------

def check_entry(e, ids, names):
    errs, warns = [], []
    eid = str(e.get("id") or "")
    if not eid:
        errs.append("缺少 id")
    elif eid in ids:
        errs.append(f"id 重复: {eid}")
    if not e.get("name"):
        errs.append(f"{eid}: 缺少 name（场景名，会写进明细表「场景」列）")
    elif e.get("name") in names:
        warns.append(f"{eid}: name 与其他条目重名（{e['name']}），场景块会分不清")
    if not e.get("scene"):
        warns.append(f"{eid}: 建议补 scene（适用场合/人群）")
    if not e.get("categories"):
        warns.append(f"{eid}: 建议补 categories（用户原话的品类串，便于检索）")

    slots = e.get("slots") or []
    if len(slots) < 2:
        errs.append(f"{eid}: 槽位少于 2 个，组合撑不起结构")
    seen = set()
    for i, s in enumerate(slots, 1):
        tag = f"{eid}.slot{i}"
        nm = s.get("name")
        if not nm:
            errs.append(f"{tag}: 缺少 name")
            continue
        if nm in seen:
            errs.append(f"{tag}: 槽位名重复（{nm}）")
        seen.add(nm)
        try:
            cnt = int(s.get("count", 1))
        except Exception:
            errs.append(f"{tag}: count 不是整数")
            cnt = 1
        if cnt < 1:
            errs.append(f"{tag}: count 必须 ≥ 1")
        if not (s.get("match") or s.get("any")):
            errs.append(f"{tag}: 至少要有 match 或 any 条件（否则等于任意选品）")
        for key in ("match", "any", "prefer", "prefer_any"):
            for c in s.get(key) or []:
                try:
                    _parse_clause(c)
                except ValueError as ex:
                    errs.append(f"{tag}.{key}: {ex}")
        if s.get("prefer") and s.get("prefer_any"):
            warns.append(f"{tag}: prefer 与 prefer_any 同时存在，建议只留一个")

    for p in e.get("hot_pairs") or []:
        for side in ("a", "b"):
            if not p.get(side):
                errs.append(f"{eid}.hot_pairs[{p.get('label', '?')}]: 缺少 {side} 组条件")
                continue
            for c in p[side]:
                try:
                    _parse_clause(c)
                except ValueError as ex:
                    errs.append(f"{eid}.hot_pairs: {ex}")

    ph = e.get("price_hint") or {}
    if ph:
        lo, hi = ph.get("sum_min"), ph.get("sum_max")
        if lo is not None and hi is not None and float(lo) >= float(hi):
            errs.append(f"{eid}: price_hint.sum_min({lo}) 必须小于 sum_max({hi})")
    else:
        warns.append(f"{eid}: 建议给 price_hint，套用时才有默认预算")
    if not e.get("why") and not e.get("watch"):
        warns.append(f"{eid}: 建议补 why（为什么这个搭配好）或 watch（避坑点），否则 AI 只会照搬结构")

    # 场景簇（用户 2026-11-24 最高优先级规则）：一条收藏的结构本身跨了几个场景，必须写明，
    # 套用时照抄声明，不许让脚本自动扩簇。
    cl = e.get("clusters")
    if cl is None:
        warns.append(f"{eid}: 建议补 clusters（一个方案一个场景；跨簇条目如「粮油＋坚果」"
                     f"必须显式声明，否则套用时会按场景名自动判定、可能被闸门挡成 0 套）")
    else:
        if isinstance(cl, str):
            cl = [cl]
        if not isinstance(cl, list) or not cl:
            errs.append(f"{eid}: clusters 必须是非空数组（跨簇显式声明）或 \"*\"（豁免）")
        else:
            try:
                import scene_cluster
                valid = set(scene_cluster.keys())
            except Exception:
                valid = set()
            bad = [k for k in cl if valid and str(k) not in valid]
            if bad:
                errs.append(f"{eid}: clusters 里有未知簇 {bad}；可选 {sorted(valid)}")
    return errs, warns


# ---------------- 候选体检 ----------------

def _load_rows(pool_path):
    p = Path(pool_path)
    if not p.exists():
        return None, f"产品池不存在: {p}（先跑 extract_pool.py）"
    try:
        from gen_combo import load_pool
    except Exception as ex:
        return None, f"无法复用 gen_combo.load_pool: {ex}"
    return load_pool(str(p)), None


def pool_check(entry, rows, verbose=True):
    """逐槽位回算候选数：0 款 = 死槽（必须改条件）；无代发价 = 进不了组合池。"""
    errs = []
    eid = entry.get("id") or "?"
    for s in entry.get("slots") or []:
        hit = slot_rows(rows, s)
        prices = sorted(
            float(r["代发价"]) for r in hit
            if isinstance(r.get("代发价"), (int, float)) and r.get("代发价")
        )
        if not hit:
            errs.append(f"{eid}.{s.get('name')}: 该槽位在当前价册 0 个候选（死槽，改条件）")
            if verbose:
                print(f"  [FAIL] {eid} {s.get('name')}: 0 款")
            continue
        band = f"代发价 {prices[0]:.0f}–{prices[-1]:.0f}" if prices else "无可用代发价"
        brands = []
        for r in hit:
            b = str(r.get("品牌") or "").strip()
            if b and b not in brands:
                brands.append(b)
        if verbose:
            print(f"  [ok]   {eid} {s.get('name')}: {len(hit)} 款 | {band} | 品牌如 {', '.join(brands[:4])}")
        if not prices:
            errs.append(f"{eid}.{s.get('name')}: 候选都没有代发价，进不了组合池")
    return errs, None


# ---------------- 子命令 ----------------

def cmd_list(args):
    coll, path = load_coll(args.collection)
    rows = coll["entries"]
    if not rows:
        print(f"藏书阁还是空的（{path}）。用 add 录入第一条。")
        return 0
    print(f"藏书阁：{len(rows)} 条收藏  ({path})")
    print("-" * 100)
    for e in rows:
        cats = " + ".join(e.get("categories") or [s.get("name", "") for s in e.get("slots") or []])
        ph = e.get("price_hint") or {}
        band = f"{ph.get('sum_min')}–{ph.get('sum_max')}" if ph.get("sum_min") else "未设"
        print(f"{e.get('id', '?'):<6} {e.get('name', '')}")
        print(f"       场景: {e.get('scene', '')}")
        print(f"       品类: {cats}")
        print(f"       槽位: {len(e.get('slots') or [])} 个 | 参考档位: {band} | 录入: {e.get('added', '')}")
    print("-" * 100)
    print("套用：validate --pool build/products.jsonl → to-rules <id...> → 合进 rules.json 的 category.scenarios")
    return 0


def cmd_show(args):
    coll, _ = load_coll(args.collection)
    for e in coll["entries"]:
        if str(e.get("id")).upper() == args.id.upper():
            print(json.dumps(e, ensure_ascii=False, indent=2))
            return 0
    print(f"[error] 没有 id={args.id} 的条目，先跑 list 看有哪些")
    return 1


def cmd_validate(args):
    coll, path = load_coll(args.collection)
    targets = coll["entries"]
    if args.id:
        targets = [e for e in targets if str(e.get("id")).upper() == args.id.upper()]
        if not targets:
            print(f"[error] 没有 id={args.id} 的条目")
            return 1

    ids, names = set(), set()
    all_errs, all_warns = [], []
    for e in targets:
        errs, warns = check_entry(e, ids, names)
        ids.add(e.get("id"))
        names.add(e.get("name"))
        all_errs += errs
        all_warns += warns

    if args.pool:
        rows, err = _load_rows(args.pool)
        if err:
            print(f"[error] {err}")
            return 1
        print(f"产品池装载: {len(rows)} 行  ({args.pool})")
        print("-" * 100)
        for e in targets:
            errs, _ = pool_check(e, rows, verbose=True)
            all_errs += errs
        print("-" * 100)

    for w in all_warns:
        print(f"[warn] {w}")
    for x in all_errs:
        print(f"[fail] {x}")
    if all_errs:
        print(f"校验不通过：{len(all_errs)} 项失败 / {len(all_warns)} 项提示")
        return 1
    print(f"校验通过：{len(targets)} 条收藏，{len(all_warns)} 项提示")
    return 0


def cmd_add(args):
    coll, path = load_coll(args.collection)
    if args.json:
        src = Path(args.json)
        if not src.exists():
            print(f"[error] 找不到 {src}")
            return 1
        entry = json.loads(src.read_text(encoding="utf-8"))
    else:
        entry = {
            "name": args.name or "",
            "scene": args.scene or "",
            "desc": args.desc or "",
            "categories": [c.strip() for c in (args.categories or "").replace("，", ",").split(",") if c.strip()],
            "slots": json.loads(args.slots) if args.slots else [],
            "why": args.why or "",
            "watch": args.watch or "",
        }
    if not entry.get("name") or not entry.get("slots"):
        print("[error] 至少要有 name 与 slots（用 --json 传完整定义最稳）")
        return 1

    if args.id:
        entry["id"] = args.id.upper()
    else:
        entry["id"] = next_id(coll)
    entry.setdefault("added", args.date)
    entry.setdefault("source", "用户录入")
    if args.tag:
        entry["scene_tags"] = [t.strip() for t in args.tag.replace("，", ",").split(",") if t.strip()]

    errs, warns = check_entry(entry, {e.get("id") for e in coll["entries"]},
                              {e.get("name") for e in coll["entries"]})
    for w in warns:
        print(f"[warn] {w}")
    if errs:
        for x in errs:
            print(f"[fail] {x}")
        print("未写入：先修掉上面的问题")
        return 1

    if args.pool:
        rows, err = _load_rows(args.pool)
        if err:
            print(f"[error] {err}")
            return 1
        print(f"候选体检（{len(rows)} 行产品池）：")
        perrs, _ = pool_check(entry, rows, verbose=True)
        if perrs:
            for x in perrs:
                print(f"[fail] {x}")
            print("未写入：槽位在最新价册里没有货，换个条件再来")
            return 1

    if args.dry_run:
        print("[dry-run] 将要写入的条目：")
        print(json.dumps(entry, ensure_ascii=False, indent=2))
        return 0

    coll["entries"].append(entry)
    coll["entries"].sort(key=lambda x: str(x.get("id")))
    coll["updated"] = args.date
    coll["version"] = int(coll.get("version") or 1) + 1
    save_coll(coll, path)
    print(f"已写入 {path}：{entry['id']} {entry['name']}（共 {len(coll['entries'])} 条）")
    print(f"下一步：同步 {MD_PATH.name} 的条目表格，再跑 validate --pool build/products.jsonl")
    return 0


def cmd_to_rules(args):
    coll, _ = load_coll(args.collection)
    by_id = {str(e.get("id")).upper(): e for e in coll["entries"]}
    blocks = []
    for eid in args.ids:
        e = by_id.get(str(eid).upper())
        if not e:
            print(f"[error] 没有 id={eid} 的条目")
            return 1
        if str(e.get("status") or "active").lower() == "paused" and not args.include_paused:
            print(f"[warn] {eid} 已暂停（status=paused），跳过；要强行用加 --include-paused")
            continue
        ph = dict(e.get("price_hint") or {})
        if args.price_min is not None:
            ph["sum_min"] = args.price_min
        if args.price_max is not None:
            ph["sum_max"] = args.price_max
        ph.pop("note", None)
        desc = e.get("desc", "") or ""
        if not args.no_source:
            tag = f"（结构来源：藏书阁 {e.get('id')}〈{e.get('name', '')}〉）"
            desc = (desc + tag) if desc else tag
        block = {
            "name": e.get("name"),
            "scene": e.get("scene", ""),
            "desc": desc,
            "max_sets": args.max_sets,
            "price": ph or {},
            "slots": e.get("slots") or [],
        }
        # 场景簇（用户 2026-11-24 最高优先级规则）：藏书阁条目是用户亲自点头的结构，
        # 跨簇要照抄条目里的 clusters 声明，不许套用后再由脚本自动扩簇。
        if e.get("clusters"):
            block["clusters"] = list(e["clusters"])
        else:
            print(f"[warn] {eid}〈{e.get('name', '')}〉没有 clusters 声明："
                  f"本次按场景名自动判定，若该条目跨簇（如粮油＋坚果）会被闸门挡成 0 套；"
                  f"建议先补条目 clusters（见 references/collection.md 第六节）")
        if e.get("hot_pairs"):
            block["hot_pairs"] = e["hot_pairs"]
        blocks.append(block)

    if not blocks:
        print("[error] 没有可转的条目（是否都被暂停了？加 --include-paused）")
        return 1

    payload = {"category": {"scenarios": blocks}}
    text = json.dumps(payload, ensure_ascii=False, indent=2)
    if args.out:
        Path(args.out).parent.mkdir(parents=True, exist_ok=True)
        Path(args.out).write_text(text + "\n", encoding="utf-8")
        print(f"已写出 {args.out}（{len(blocks)} 个场景块）")
        print("合并方式：把 scenarios 数组追加进 rules.json 的 category.scenarios；"
              "本单有明确预算时用它覆盖 price；其余字段（exclude/brand_tier）照本单需求补")
    else:
        print(text)
    return 0


def main():
    ap = argparse.ArgumentParser(description="藏书阁：优秀组合搭配的收藏与调用")
    ap.add_argument("--collection", help=f"收藏库路径，默认 {DEFAULT_COLLECTION}")
    sub = ap.add_subparsers(dest="cmd")

    p = sub.add_parser("list", help="列出收藏条目")
    p.set_defaults(func=cmd_list)

    p = sub.add_parser("show", help="打印单条定义")
    p.add_argument("id")
    p.set_defaults(func=cmd_show)

    p = sub.add_parser("validate", help="校验结构，可回算候选数")
    p.add_argument("--pool", help="products.jsonl，给了就逐槽位回算候选数（防死槽）")
    p.add_argument("--id", help="只校验某一条")
    p.set_defaults(func=cmd_validate)

    p = sub.add_parser("add", help="新增收藏（自动分配 id）")
    p.add_argument("--json", help="完整条目 JSON 文件（推荐）")
    p.add_argument("--id", help="手动指定 id，默认自动 C0NN")
    p.add_argument("--name")
    p.add_argument("--scene")
    p.add_argument("--desc")
    p.add_argument("--categories", help="用逗号分隔的品类串，保留用户原话")
    p.add_argument("--slots", help="槽位 JSON 数组字符串")
    p.add_argument("--why", help="为什么这个搭配好")
    p.add_argument("--watch", help="避坑点")
    p.add_argument("--tag", help="场景标签，逗号分隔")
    p.add_argument("--pool", help="products.jsonl：给了就当场体检候选，死槽直接拒收")
    p.add_argument("--date", default=None, help="录入日期 YYYY-MM-DD，默认今天")
    p.add_argument("--dry-run", action="store_true")
    p.set_defaults(func=cmd_add)

    p = sub.add_parser("to-rules", help="转成 rules.json 的场景块")
    p.add_argument("ids", nargs="+")
    p.add_argument("--out", help="写到文件；不给就打到 stdout")
    p.add_argument("--max-sets", type=int, default=2, dest="max_sets")
    p.add_argument("--price-min", type=float, default=None, dest="price_min")
    p.add_argument("--price-max", type=float, default=None, dest="price_max")
    p.add_argument("--include-paused", action="store_true", dest="include_paused",
                   help="连 status=paused 的条目也转（默认跳过）")
    p.add_argument("--no-source", action="store_true", dest="no_source",
                   help="不在场景 desc 里标注「结构来源：藏书阁 Cxxx」（默认标注，便于交付表追溯）")
    p.set_defaults(func=cmd_to_rules)

    args = ap.parse_args()
    if not args.cmd:
        ap.print_help()
        return 0
    if args.cmd == "add" and not args.date:
        import datetime
        args.date = datetime.date.today().isoformat()
    return args.func(args) or 0


if __name__ == "__main__":
    sys.path.insert(0, str(HERE))
    sys.exit(main())
