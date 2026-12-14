# 产品组合生成器 · product-combo-generator

> **版本 v2.9.0** ｜ 打包时间 2026-12-15 00:15（GMT+8） ｜ 版本历史见 [RELEASES.md](RELEASES.md)、校验值见 [VERSION.md](VERSION.md)

按使用场景把「产品属性表（价册）」在本地算成产品组合方案表的技能包：单场景多方案（早餐、待客、年货、送礼、孝敬长辈、上海伴手礼等，每个场景 1–3 套）与多场景通用套；全部计算在本地 Python 里完成，对话里只输出规则摘要、方案概览与质检结论。

## 核心硬约束

1. **一个方案只服务一个场景** —— 米面粮油（厨房刚需簇）不与坚果/糕点/肉休食/饮料（休闲待客簇）混套，跨簇整套作废。
2. **同一方案内不放同性质产品** —— 按【品名】归族，品名代表的大类也算（如阿胶糕＝糕点族），无兜底路径。
3. **同一档位多上【定制】【入仓】、少出现相同【品名】** —— 挑选按定制件数前置，品名唯一不放宽，候选不够宁可少出套数。

其余默认口径：单件倍率 1.2–3.0、可识别品牌白名单、三层优先（定制/入仓 → 知名品牌 → 其他）、选品不看链接、档位市场价门槛（Σ市场价 ≥ 档位价 × 1.2）、档位策略层（100–1000 档语义升级 / 件数递减 / ≥600 档锚点）、品牌锚点固定套、档期品牌优先（12-01~02-28）、价格倒挂商品全局硬排除、库存售罄后下架商品永久排除等。完整规则见 `SKILL.md`（**固定口径 0–66**）。

## 交付形态

- 一个档位一张工作表，25 列表头（A:W 价册属性 + X:Y 动态合计），序号与合计列纵向合并，微软雅黑 12。
- 工作表按方案分组（同一 `tier` 落同一张表）、页面缩放固定 50%、同表内品名不重复。
- 默认只输出一份 WPS 主文件（单元格内嵌产品原图，DISPIMG）；需要微软 Excel 看图时打开 `other.excel_compat_copy` 生成兼容版。
- 渲染后自动质检（`qc_combo.py`），并配套 `selfcheck.py` 自检自愈闭环，逐项给出通过/不通过结论。

## 目录结构

```
product-combo-generator-v2.9.0/
├── SKILL.md              # 技能主文档：硬约束、固定口径 0–66、模板与质检规则（2540 行）
├── _user_meta.json       # 技能元信息（来源 / 安装时间 / 是否用户改过）
├── assets/
│   ├── catalog/          # 价册目录快照 pool_catalog.json + 主选品目录 xlsx
│   ├── ppt_template/     # 甜卿方案模板 8.26 / 单品模板 9.2 + 生成与质检样例脚本
│   ├── 返回模板.xlsx      # 交付表模板（26 列 / 25 列表头）
│   ├── scene.clusters.json / nature.rules.json / tier.strategy.json / slot_alias.json
│   ├── brand.index.json / brand_rating*.xlsx / shanghai.brands.json
│   ├── selection.json / rules.sample.json / collection.json（藏书阁）
│   └── fixed.sets*.json / anchor.scene.sets.json / date.brand.prefer.json / seasonal.chunjie.json …
├── scripts/              # 39 个 Python + 4 个 JS：枚举 / 渲染 / 质检 / 目录与快照 / PPT / 单品清单
├── references/           # 8 篇：rules / scenarios / schema / output-template / collection / 上海品牌 / 预热任务
├── VERSION.md            # 版本、打包时间、校验值
├── RELEASES.md           # 版本记录（含 v2.6.4 / v2.7.2 历史）
└── MANIFEST.sha256       # 100 个文件的 SHA256 校验清单
```

## 常用脚本

| 脚本 | 作用 |
| --- | --- |
| `scripts/run_pipeline.py` | 一次跑通：刷新来源 → 目录 apply → 组合枚举 → 渲染 → 质检 |
| `scripts/gen_combo.py` | 组合枚举（三条硬约束 + 三层优先 + 档位策略层） |
| `scripts/render_combo.py` | 出 xlsx（模板列序、缩放 50%、内嵌原图） |
| `scripts/qc_combo.py` | 逐套复算质检 |
| `scripts/selfcheck.py` | 技能更新后的自检自愈闭环（固定口径 54） |
| `scripts/pool_catalog.py` | 选品目录构建 / 刷新 / apply（`sku_key` 身份对齐、条码去重） |
| `scripts/ppt_single.py` / `ppt_from_summary.py` | 方案 / 单品清单转 PPT |

## 使用方式

1. 把整个目录放到 WorkBuddy 的技能目录：`~/.workbuddy/skills/product-combo-generator/`（或项目内 `.workbuddy/skills/`）。
2. 在对话中触发：`生成产品组合方案`、`做组合方案`、`按场景出方案`、`凑一套礼盒组合`、`全部用上海品牌` 等。
3. 需要价册刷新时按 `SKILL.md` 的快照流程拉取，再跑 `scripts/` 下的流水线脚本。

## 校验

```bash
sha256sum -c MANIFEST.sha256
```

## 说明

- 本仓库为技能本体归档（非运行产物）。根 `build/`（约 12 MB 运行产物）、`scripts/build/`、`__pycache__`、`*.pyc` 均未纳入，跑一次流水线会自动重建。
- 价册目录快照为打包时间点的版本，行情与价格会随后续价册刷新变化。
