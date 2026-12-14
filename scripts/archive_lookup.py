#!/usr/bin/env python3
"""只读检索【产品方案档案库】，给组合方案生成做前置复用判断。

只读：不写档案库、不改条目、不联网。数据源为档案库的 索引.csv 或各条目 meta.json。
输出 top N 命中、匹配理由、差异字段、建议动作（exact / similar / none）。
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
from pathlib import Path

DEFAULT_ARCHIVE_ROOT = "D:/产品方案档案库"

INDEX_FIELDS = [
    "编号", "收录日期", "方案名称", "客户/项目", "节日/场景", "档位区间", "套数", "品数",
    "预算", "价格体系", "渠道", "来源价册", "快照日期", "标签", "内容指纹",
    "源文件路径", "版本", "质检结论", "原始需求原话", "备注", "条目路径",
]

# 字段权重：价格体系、场景、方案名与档位是复用的核心判据
FIELD_WEIGHTS = {
    "方案名称": 1.5,
    "客户/项目": 1.2,
    "节日/场景": 1.5,
    "档位区间": 1.2,
    "预算": 1.0,
    "价格体系": 1.5,
    "标签": 0.8,
    "原始需求原话": 1.0,
    "规则口径摘要": 0.8,
    "套数": 0.4,
    "备注": 0.3,
}
EXPLICIT_BOOST = 2.5
EXACT_MIN_SCORE = 65
SIMILAR_MIN_SCORE = 30
PLACEHOLDER = "/"

STRUCTURED_MAP = {
    "name": "方案名称",
    "customer": "客户/项目",
    "scene": "节日/场景",
    "tiers": "档位区间",
    "sets": "套数",
    "budget": "预算",
    "price_field": "价格体系",
}


def norm(text: object) -> str:
    return re.sub(r"[\s\u3000]+", "", str(text or "").strip().lower())


def tokenize(text: object) -> set[str]:
    value = norm(text)
    tokens: set[str] = set()
    for run in re.findall(r"[\u4e00-\u9fff]+", value):
        tokens.add(run)
        if len(run) >= 2:
            tokens.update(run[i:i + 2] for i in range(len(run) - 1))
        if len(run) >= 4:
            tokens.update(run[i:i + 3] for i in range(len(run) - 2))
    tokens.update(re.findall(r"[a-z0-9]+", value))
    return tokens


def numbers(text: object) -> set[str]:
    return set(re.findall(r"\d+(?:\.\d+)?", norm(text)))


def similarity(left: object, right: object) -> float:
    a, b = norm(left), norm(right)
    if not a or not b:
        return 0.0
    ta, tb = tokenize(a), tokenize(b)
    dice = 2 * len(ta & tb) / (len(ta) + len(tb)) if ta and tb else 0.0
    na, nb = numbers(a), numbers(b)
    num_score = 2 * len(na & nb) / (len(na) + len(nb)) if na and nb else 0.0
    return round(min(1.0, 0.75 * dice + 0.25 * num_score), 4)


def read_index(root: Path) -> tuple[list[dict], str]:
    csv_path = root / "索引.csv"
    if csv_path.is_file():
        try:
            with csv_path.open("r", encoding="utf-8-sig", newline="") as handle:
                rows = [dict(row) for row in csv.DictReader(handle)]
            if rows:
                return rows, "索引.csv"
        except (OSError, UnicodeError, csv.Error):
            pass

    # 索引缺失或写坏时直接扫条目 meta.json，不因此中断前置检索
    rows = []
    for meta_file in sorted(root.glob("*/meta.json")):
        try:
            meta = json.loads(meta_file.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError, UnicodeError):
            continue
        meta.setdefault("条目路径", str(meta_file.parent))
        rows.append(meta)
    return rows, "meta.json（索引缺失/滞后）"


def display(value: object, limit: int = 90) -> str:
    text = str(value or PLACEHOLDER)
    return text if len(text) <= limit else text[:limit] + "…"


def resolve_main_table(entry: dict, root: Path) -> tuple[str, bool]:
    entry_dir = Path(str(entry.get("条目路径") or ""))
    if not entry_dir.is_absolute():
        entry_dir = root / entry_dir
    name = str(entry.get("主表文件名") or "").strip()
    candidates = []
    if name and (entry_dir / name).is_file():
        candidates.append(entry_dir / name)
    else:
        candidates = [
            path for path in entry_dir.glob("*.xlsx")
            if not path.name.startswith("~$")
            and "_tmp" not in path.name
            and "兼容版" not in path.name
        ] if entry_dir.is_dir() else []
    if not candidates:
        return "", False
    return str(candidates[0]), len(candidates) > 1


def score_entry(entry: dict, query_text: str, structured: dict[str, str], root: Path) -> dict:
    matched: list[str] = []
    differences: list[str] = []
    total = 0.0
    weight_sum = 0.0
    structured_scores: dict[str, float] = {}

    for field, weight in FIELD_WEIGHTS.items():
        archive_value = entry.get(field, PLACEHOLDER)
        if field in STRUCTURED_MAP.values():
            continue
        value = similarity(query_text, archive_value)
        total += weight * value
        weight_sum += weight
        if value >= 0.5:
            matched.append(field)

    for arg_name, field in STRUCTURED_MAP.items():
        query_value = structured.get(arg_name, "")
        if not query_value:
            continue
        archive_value = entry.get(field, PLACEHOLDER)
        value = similarity(query_value, archive_value)
        structured_scores[field] = value
        total += EXPLICIT_BOOST * FIELD_WEIGHTS.get(field, 1.0) * value
        weight_sum += EXPLICIT_BOOST * FIELD_WEIGHTS.get(field, 1.0)
        if value >= 0.5:
            matched.append(field + "（本次点名）")
        else:
            differences.append(f"{field}：档案={display(archive_value)}，本次={display(query_value)}")

    score = int(round(100 * total / weight_sum)) if weight_sum else 0
    vetoes: list[str] = []
    if "price_field" in structured and structured_scores.get("价格体系", 0) < 0.75:
        vetoes.append("价格体系与档案不一致（代发价/集采价/京顺代发价不可混用）")
    if "budget" in structured and structured_scores.get("预算", 0) < 0.5:
        if structured_scores.get("档位区间", 1) < 0.5:
            vetoes.append("预算/档位与档案不一致")

    field_fallback = lambda name: structured_scores.get(name, similarity(query_text, entry.get(name, "")))
    can_be_exact = (
        score >= EXACT_MIN_SCORE
        and not vetoes
        and field_fallback("价格体系") >= 0.75
        and field_fallback("节日/场景") >= 0.55
        and (field_fallback("档位区间") >= 0.55 or field_fallback("预算") >= 0.55)
    )
    if can_be_exact:
        mode = "exact"
    elif score >= SIMILAR_MIN_SCORE:
        mode = "similar"
    else:
        mode = "none"

    main_table, ambiguous = resolve_main_table(entry, root)
    return {
        "编号": str(entry.get("编号") or PLACEHOLDER),
        "方案名称": str(entry.get("方案名称") or PLACEHOLDER),
        "条目路径": str(entry.get("条目路径") or PLACEHOLDER),
        "主表路径": main_table,
        "主表多份需人工确认": ambiguous,
        "说明页路径": str(Path(str(entry.get("条目路径") or "")) / "说明.md"),
        "来源价册": str(entry.get("来源价册") or PLACEHOLDER),
        "快照日期": str(entry.get("快照日期") or PLACEHOLDER),
        "规则口径": display(entry.get("规则口径摘要") or entry.get("标签") or "", 300),
        "分数": score,
        "复用方式": mode,
        "命中字段": matched[:8],
        "差异字段": differences,
        "否决原因": vetoes,
        "条目摘要": {k: display(entry.get(k), 160) for k in (
            "客户/项目", "节日/场景", "档位区间", "预算", "价格体系", "套数", "质检结论",
        )},
    }


def main() -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except AttributeError:
        pass

    parser = argparse.ArgumentParser(description="只读检索产品方案档案库，判断能否直接复用或稍改复用")
    parser.add_argument("--archive-root", default=DEFAULT_ARCHIVE_ROOT, help="档案库根目录，默认 D:/产品方案档案库")
    parser.add_argument("--demand", default="", help="本次需求原话（整段文本）")
    parser.add_argument("--demand-file", default="", help="从文件读需求原话，适合长文本")
    parser.add_argument("--name", default="", help="期望方案名")
    parser.add_argument("--customer", default="", help="客户/项目")
    parser.add_argument("--scene", default="", help="节日/场景")
    parser.add_argument("--tiers", default="", help="档位区间，如 80/160/240 或 200-250")
    parser.add_argument("--sets", default="", help="套数，如 30 套")
    parser.add_argument("--budget", default="", help="预算口径，如 各档代发价合计上限 800 元")
    parser.add_argument("--price-field", default="", help="价格体系：代发价/集采价/京东/顺丰代发价")
    parser.add_argument("--top", type=int, default=5, help="输出前 N 条，默认 5")
    parser.add_argument("--min-score", type=int, default=SIMILAR_MIN_SCORE, help="低于该分不列为候选，默认 30")
    parser.add_argument("--json", default="", help="同时把完整结果写入指定 JSON 文件")
    args = parser.parse_args()

    demand = args.demand.strip()
    if args.demand_file:
        try:
            demand = Path(args.demand_file).read_text(encoding="utf-8").strip() or demand
        except (OSError, UnicodeError) as exc:
            print(json.dumps({"status": "error", "error": "demand_file_unreadable", "detail": str(exc)}, ensure_ascii=False))
            return 2

    structured = {
        key: getattr(args, key).strip()
        for key in STRUCTURED_MAP
        if getattr(args, key).strip()
    }
    query_text = " ".join(part for part in [demand, *structured.values()] if part)
    if not query_text:
        print(json.dumps({"status": "error", "error": "empty_query", "hint": "传 --demand 或至少一个结构化字段"}, ensure_ascii=False))
        return 2

    root = Path(args.archive_root).expanduser()
    entries, source = read_index(root) if root.is_dir() else ([], "档案库目录不存在")
    matches = [score_entry(entry, query_text, structured, root) for entry in entries]
    matches = [item for item in matches if item["分数"] >= args.min_score]
    matches.sort(key=lambda item: (-item["分数"], item["编号"]))
    matches = matches[:max(1, args.top)]

    recommendation = "none"
    if matches:
        recommendation = "exact" if matches[0]["复用方式"] == "exact" else "similar"

    notes = []
    if not root.is_dir():
        notes.append(f"档案库目录不存在：{root}；照常新编，不阻塞组合方案生成")
    elif not entries:
        notes.append("档案库为空或索引/元数据读不到；照常新编")
    elif source.startswith("meta.json"):
        notes.append("索引.csv 缺失或读失败，已直接扫条目 meta.json；建议回档案库技能重生成索引")
    if recommendation == "exact":
        notes.append("可直接复用：先核对来源价册与快照日期；价格/货品口径已变则改走 similar 路径")
    elif recommendation == "similar":
        notes.append("仅借结构与规则口径，用当前价册重跑枚举；不照搬档案里的 SKU 和价格")
    else:
        notes.append("没有可复用条目，照常按场景与规则新编")

    result = {
        "status": "ok",
        "archive_root": str(root),
        "data_source": source,
        "entry_count": len(entries),
        "query": {"demand": demand, "structured": structured},
        "recommendation": recommendation,
        "notes": notes,
        "matches": matches,
    }

    print(f"档案库检索：{source}，共 {len(entries)} 条，候选 {len(matches)} 条，建议：{recommendation}")
    for i, item in enumerate(matches, 1):
        print(f"[{i}] {item['分数']}分 / {item['复用方式']} / {item['编号']} / {item['方案名称']}")
        print(f"    主表：{item['主表路径'] or '未找到（人工确认）'}")
        print(f"    命中：{'、'.join(item['命中字段']) or '无'}")
        if item["差异字段"]:
            print(f"    差异：{'；'.join(item['差异字段'])}")
        if item["否决原因"]:
            print(f"    否决：{'；'.join(item['否决原因'])}")
    for note in notes:
        print(f"提示：{note}")

    if args.json:
        out = Path(args.json)
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"结果 JSON：{out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
