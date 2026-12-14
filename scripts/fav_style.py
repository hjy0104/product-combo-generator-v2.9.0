# -*- coding: utf-8 -*-
"""用户偏好组合方式（assets/user.favorite_styles.json）查询与规则草稿。

用法：
  python scripts/fav_style.py list                       # 列出所有偏好模式
  python scripts/fav_style.py show F05                   # 看单条完整定义
  python scripts/fav_style.py match "全部用定制和入仓搭配"  # 按触发词匹配该用哪个模式
  python scripts/fav_style.py draft F05 --out build/rules_fav.json --pool build/products.jsonl
      # 出模式对应的 rules 草稿（F05/F02 用；F01 走 collection.py to-rules，F04 是锚点单套）
"""
import argparse
import json
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
SKILL = HERE.parent
CFG = SKILL / "assets/user.favorite_styles.json"

SCENES = {
    "年货待客": {
        "scene": "春节/中秋家里来客，拆袋即摆盘",
        "clusters": ["snack"],
    },
    "办公室下午茶": {
        "scene": "工作日办公室分享、下午茶拼单",
        "clusters": ["snack"],
    },
    "孝敬长辈": {
        "scene": "春节/中秋走亲访友，送爸妈长辈",
        "clusters": ["snack", "breakfast"],
    },
    "夜宵下酒": {
        "scene": "朋友小聚、夜宵佐酒",
        "clusters": ["snack"],
    },
    "早餐主食": {
        "scene": "家庭早餐、日常刚需囤货",
        "clusters": ["staple", "breakfast"],
    },
}

# 经 2026-11-27 实跑验证的槽位（族独立、簇合规、全礼盒）
SLOTS = {
    "F02": {
        "年货待客": [
            ("定制坚果礼盒", ["大类 含 坚果", "大类 含 果仁", "大类 含 果类加工", "品名 含 坚果"], "dz"),
            ("入仓糕点礼盒", ["大类 = 焙烤食品", "品名 含 糕点", "品名 含 酥"], "rc"),
            ("定制卤味礼盒", ["大类 = 熟肉制品", "品名 含 卤味", "品名 含 肉脯"], "dz"),
            ("入仓饮料礼盒", ["大类 含 软饮料", "大类 含 饮料", "大类 含 果蔬汁", "品名 含 茶"], "rc"),
        ],
        "办公室下午茶": [
            ("定制茶礼盒", ["大类 = 精制茶", "大类 含 茶叶", "品名 含 茶"], "dz"),
            ("入仓糕点礼盒", ["大类 = 焙烤食品", "品名 含 糕点", "品名 含 酥"], "rc"),
            ("定制糖巧礼盒", ["大类 含 糖果", "大类 含 巧克力", "大类 = 巧克力制品", "大类 含 蜜饯", "大类 含 果干"], "dz"),
            ("入仓坚果礼盒", ["大类 含 坚果", "大类 含 果仁", "大类 含 果类加工", "品名 含 坚果"], "rc"),
        ],
        "孝敬长辈": [
            ("定制奶礼盒", ["大类 含 乳制品", "品名 含 牛奶"], "dz"),
            ("入仓坚果礼盒", ["大类 含 坚果", "大类 含 果仁", "大类 含 果类加工", "品名 含 坚果"], "rc"),
            ("定制茶礼盒", ["大类 = 精制茶", "大类 含 茶叶", "品名 含 茶"], "dz"),
            ("入仓糕点礼盒", ["大类 = 焙烤食品", "品名 含 糕点", "品名 含 酥"], "rc"),
        ],
        "夜宵下酒": [
            ("定制卤味礼盒", ["大类 = 熟肉制品", "品名 含 卤味", "品名 含 肉脯"], "dz"),
            ("入仓坚果礼盒", ["大类 含 坚果", "大类 含 果仁", "大类 含 果类加工", "品名 含 坚果"], "rc"),
            ("定制饮料礼盒", ["大类 含 软饮料", "大类 含 饮料", "大类 含 果蔬汁", "品名 含 茶"], "dz"),
            ("入仓糖巧礼盒", ["大类 含 糖果", "大类 含 巧克力", "大类 = 巧克力制品", "大类 含 蜜饯", "大类 含 果干"], "rc"),
        ],
        "早餐主食": [
            ("定制大米礼盒", ["大类 = 大米", "品名 含 大米"], "dz"),
            ("入仓杂粮礼盒", ["大类 含 谷物加工", "大类 含 谷物制品类罐头", "品名 含 杂粮", "品名 含 玉米"], "rc"),
            ("定制牛奶礼盒", ["大类 含 乳制品", "品名 含 牛奶"], "dz"),
            ("入仓油礼盒", ["大类 = 植物油", "品名 含 食用油", "品名 含 橄榄油"], "rc"),
        ],
    },
    "F05": {
        "年货待客": [
            ("定制坚果礼盒", ["大类 含 坚果", "大类 含 果仁", "大类 含 果类加工", "品名 含 坚果"], "dz"),
            ("入仓糕点礼盒", ["大类 = 焙烤食品", "品名 含 糕点", "品名 含 酥"], "rc"),
            ("定制卤味礼盒", ["大类 = 熟肉制品", "品名 含 卤味", "品名 含 肉脯"], "dz"),
            ("入仓饮料礼盒", ["大类 含 软饮料", "大类 含 饮料", "大类 含 果蔬汁", "品名 含 茶"], "rc"),
        ],
        "办公室下午茶": [
            ("定制茶礼盒", ["大类 = 精制茶", "大类 含 茶叶", "品名 含 茶"], "dz"),
            ("入仓糕点礼盒", ["大类 = 焙烤食品", "品名 含 糕点", "品名 含 酥"], "rc"),
            ("定制糖巧礼盒", ["大类 含 糖果", "大类 含 巧克力", "大类 = 巧克力制品", "大类 含 蜜饯", "大类 含 果干"], "dz"),
            ("入仓坚果礼盒", ["大类 含 坚果", "大类 含 果仁", "大类 含 果类加工", "品名 含 坚果"], "rc"),
        ],
        "孝敬长辈": [
            ("定制奶礼盒", ["大类 含 乳制品", "品名 含 牛奶"], "dz"),
            ("入仓糕点礼盒", ["大类 = 焙烤食品", "品名 含 糕点", "品名 含 酥"], "rc"),
            ("定制茶礼盒", ["大类 = 精制茶", "大类 含 茶叶", "品名 含 茶"], "dz"),
            ("入仓坚果礼盒", ["大类 含 坚果", "大类 含 果仁", "大类 含 果类加工", "品名 含 坚果"], "rc"),
        ],
        "夜宵下酒": [
            ("定制卤味礼盒", ["大类 = 熟肉制品", "品名 含 卤味", "品名 含 肉脯"], "dz"),
            ("入仓坚果礼盒", ["大类 含 坚果", "大类 含 果仁", "大类 含 果类加工", "品名 含 坚果"], "rc"),
            ("定制饮料礼盒", ["大类 含 软饮料", "大类 含 饮料", "大类 含 果蔬汁", "品名 含 茶"], "dz"),
            ("入仓糕点礼盒", ["大类 = 焙烤食品", "品名 含 糕点", "品名 含 酥"], "rc"),
        ],
        "早餐主食": [
            ("定制粥羹礼盒", ["品名 含 米稀", "品名 含 麦片", "大类 含 冲调"], "dz"),
            ("入仓杂粮礼盒", ["大类 含 谷物加工", "大类 含 谷物制品类罐头", "品名 含 杂粮", "品名 含 玉米"], "rc"),
            ("定制奶礼盒", ["大类 含 乳制品", "品名 含 牛奶"], "dz"),
            ("入仓油礼盒", ["大类 = 植物油", "品名 含 食用油", "品名 含 橄榄油"], "rc"),
        ],
    },
}


def load():
    return json.loads(CFG.read_text(encoding="utf-8"))


def by_id(cfg, sid):
    for s in cfg["styles"]:
        if s["id"].upper() == sid.upper():
            return s
    raise SystemExit("没有这个模式：%s（用 list 看全部）" % sid)


def cmd_list(cfg, args):
    print("用户偏好组合方式（优先级：仅次三条最高硬约束）")
    for s in sorted(cfg["styles"], key=lambda x: x["priority"]):
        print("  %-4s P%d %-22s %s" % (s["id"], s["priority"], s["name"], s["pattern"]))
    print("\n叠加口径：F03 全礼盒（品名 不含 礼），可与任一模式叠加。")


def cmd_show(cfg, args):
    s = by_id(cfg, args.style)
    print(json.dumps(s, ensure_ascii=False, indent=1))


def cmd_match(cfg, args):
    text = str(args.text)
    hits = []
    for s in cfg["styles"]:
        words = [str(w) for w in (s.get("trigger") or [])] + [str(a) for a in (s.get("aliases") or [])]
        n = sum(1 for w in words if w and w in text)
        if n:
            hits.append((n, s))
    if not hits:
        print("没匹配到偏好模式：%s" % text)
        return
    hits.sort(key=lambda x: (-x[0], x[1]["priority"]))
    print("匹配到 %d 个模式：" % len(hits))
    for n, s in hits:
        print("  %s P%d %s（命中 %d 个触发词）" % (s["id"], s["priority"], s["name"], n))
    print("→ 建议优先用：%s" % hits[0][1]["id"])


def slot_obj(name, category_any, kind, known=(), dz=(), rc=()):
    return {
        "name": name,
        "count": 1,
        "match": list(dz if kind == "dz" else rc),
        "any": list(category_any),
    }


def cmd_draft(cfg, args):
    s = by_id(cfg, args.style)
    sid = s["id"].upper()
    if sid not in SLOTS:
        print("模式 %s 没有可直接出 rules 的槽位定义。" % sid)
        print("  F01 → python scripts/collection.py to-rules C004 C002 --max-sets 3 "
              "--price-min %s --price-max %s --out build/collection_blocks.json"
              % (s["price"]["sum_min"], s["price"]["sum_max"]))
        print("  F04 → 单套品牌锚点，参考 build/make_rules_zbh.py 里的 4 槽写法")
        raise SystemExit(2)

    sel = json.loads((SKILL / "assets/selection.json").read_text(encoding="utf-8"))
    brand = "品牌 在 " + ",".join(str(x).strip() for x in sel["brands"]["allow_recognized"] if str(x).strip())
    DZ = list(s["slot_rules"]["定制槽"])
    RC = list(s["slot_rules"].get("入仓槽") or s["slot_rules"].get("知名槽") or [])
    if sid == "F02":
        # 知名槽必须排除两类优先标记，且限定白名单品牌，否则会被定制款吞掉
        RC = ["备注 不含 定制", "备注 不含 入仓", brand, "品名 不含 赠品"]

    scenarios = []
    for name in s["scenarios"]:
        meta = SCENES[name]
        slots = [slot_obj(n, cat, kind, dz=DZ, rc=RC) for n, cat, kind in SLOTS[sid][name]]
        scenarios.append({
            "name": name,
            "scene": meta["scene"],
            "desc": "模式 %s：%s" % (sid, s["pattern"]),
            "clusters": meta["clusters"],
            "max_sets": 1,
            "price": dict(s["price"]),
            "slots": slots,
        })

    rules = {
        "name": "甜卿-%s（集采%s-%s·%d场景%d套）" % (
            s["name"], s["price"]["sum_min"], s["price"]["sum_max"], len(scenarios), len(scenarios)),
        "_说明": "模式来源 assets/user.favorite_styles.json %s（用户偏好、优先级仅次三条最高硬约束）。" % sid,
        "sources": ["A", "B"],
        "seasonal": {"mode": "off"},
        "price": dict(s["price"], quote_ratio=0.6, round_to=5),
        "category": {
            "unique_nature": True,
            "unique_scene": True,
            "exclude": list(s["slot_rules"]["全局exclude"]),
            "scenarios": scenarios,
        },
        "other": {
            "max_sets": len(scenarios), "candidate_top": 60, "name_unique_scope": "auto",
            "require_image": True, "brand_unique_in_set": True,
            "name_unique_in_set": True, "name_unique_across_sets": True,
        },
    }
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(rules, ensure_ascii=False, indent=1), encoding="utf-8")
    print("已写 %s（%s，%d 场景，每场景 4 槽）" % (out, sid, len(scenarios)))
    if args.pool and Path(args.pool).exists():
        print("体检：python scripts/collection.py validate --pool %s  # 再看 run_pipeline 的槽位候选日志" % args.pool)
    print("跑流水线时务必带 %s" % " ".join(s["pipeline_args"]))


def main():
    ap = argparse.ArgumentParser(description="用户偏好组合方式查询与规则草稿")
    ap.add_argument("--config", default=str(CFG))
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("list")
    p = sub.add_parser("show"); p.add_argument("style")
    p = sub.add_parser("match"); p.add_argument("text")
    p = sub.add_parser("draft"); p.add_argument("style"); p.add_argument("--out", default="build/rules_fav.json")
    p.add_argument("--pool", default="")
    args = ap.parse_args()
    cfg = json.loads(Path(args.config).read_text(encoding="utf-8"))
    {"list": cmd_list, "show": cmd_show, "match": cmd_match, "draft": cmd_draft}[args.cmd](cfg, args)


if __name__ == "__main__":
    main()
