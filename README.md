# 产品组合生成器 · product-combo-generator

> **版本 v2.9.0（2026-12-16 增量同步）** ｜ 打包时间 2026-12-16 13:40（GMT+8） ｜ 版本历史见 [RELEASES.md](RELEASES.md)、校验值见 [VERSION.md](VERSION.md)

按使用场景把「产品属性表（价册）」在本地算成产品组合方案表的技能包：单场景多方案（早餐、待客、年货、送礼、孝敬长辈、上海伴手礼等，每个场景 1–3 套）与多场景通用套；全部计算在本地 Python 里完成，对话里只输出规则摘要、方案概览与质检结论。

## 核心硬约束

1. **一个方案只服务一个场景** —— 米面粮油（厨房刚需簇）不与坚果/糕点/肉休食/饮料（休闲待客簇）混套，跨簇整套作废。
2. **同一方案内不放同性质产品** —— 按【品名】归族，品名代表的大类也算（如阿胶糕＝糕点族），无兜底路径。
3. **同一档位多上【定制】【入仓】、少出现相同【品名】** —— 挑选按定制件数前置，品名唯一不放宽，候选不够宁可少出套数。

其余默认口径：单件倍率 1.2–3.0、可识别品牌白名单、三层优先（定制/入仓 → 知名品牌 → 其他）、选品不看链接、档位市场价门槛（Σ市场价 ≥ 档位价 × 1.2）、档位策略层、品牌锚点固定套、档期品牌优先、价格倒挂商品全局硬排除、库存售罄后下架商品永久排除等。完整规则见 `SKILL.md`（固定口径 0–66）。

## 交付形态

- 一个档位一张工作表，25 列表头（A:W 价册属性 + X:Y 动态合计），序号与合计列纵向合并，微软雅黑 12。
- 工作表按方案分组（同一 `tier` 落同一张表）、页面缩放固定 50%、同表内品名不重复。
- 默认只输出一份 WPS 主文件（单元格内嵌产品原图，DISPIMG）；需要微软 Excel 看图时打开 `other.excel_compat_copy` 生成兼容版。
- 渲染后自动质检（`qc_combo.py`），并配套 `selfcheck.py` 自检自愈闭环，逐项给出通过/不通过结论。

## 目录结构

```
product-combo-generator-v2.9.0/
├── SKILL.md              # 技能主文档：硬约束、固定口径 0–66、模板与质检规则（2479 行）
├── _user_meta.json       # 技能元信息
├── assets/
│   ├── catalog/          # 价册目录快照 + 主选品目录 xlsx
│   ├── golden/           # golden 测试用例（新增）
│   ├── ppt_template/     # 甜卿方案/单品模板 + 生成与质检样例脚本
│   ├── 返回模板.xlsx      # 交付表模板
│   └── scene.clusters.json / nature.rules.json / selection.json / proportion.templates.json …
├── scripts/              # Python + JS：枚举 / 渲染 / 质检 / golden_guard / 目录与快照 / PPT / 单品清单
├── references/           # rules / scenarios / schema / output-template / faq / proportions 等
├── VERSION.md            # 版本、打包时间、校验值、本次变化
├── RELEASES.md           # 版本记录（含 v2.6.4 / v2.7.2 / v2.9.0 历史）
└── MANIFEST.sha256       # 109 个文件的 SHA256 校验清单
```

## 常用脚本

| 脚本 | 作用 |
| --- | --- |
| `scripts/run_pipeline.py` | 一次跑通：刷新来源 → 目录 apply → 组合枚举 → 渲染 → 质检 |
| `scripts/gen_combo.py` | 组合枚举（三条硬约束 + 三层优先 + 档位策略层） |
| `scripts/render_combo.py` | 出 xlsx（模板列序、缩放 50%、内嵌原图） |
| `scripts/qc_combo.py` | 逐套复算质检 |
| `scripts/selfcheck.py` | 技能更新后的自检自愈闭环（固定口径 54） |
| `scripts/golden_guard.py` | golden 用例回归守护（新增） |
| `scripts/pool_catalog.py` | 选品目录构建 / 刷新 / apply（`sku_key` 身份对齐、条码去重） |
| `scripts/ppt_single.py` / `ppt_from_summary.py` | 方案 / 单品清单转 PPT |

## 使用方式

1. 把整个目录放到 WorkBuddy 的技能目录：`~/.workbuddy/skills/product-combo-generator/`（或项目内 `.workbuddy/skills/`）。
2. 在对话中触发：`生成产品组合方案`、`做组合方案`、`按场景出方案`、`凑一套礼盒组合`、`全部用上海品牌` 等。
3. 需要价册刷新时按 `SKILL.md` 的快照流程拉取，再跑 `scripts/` 下的流水线脚本。

> 表中「/」= 该项价册原表为空，不代表 0 或免费。
