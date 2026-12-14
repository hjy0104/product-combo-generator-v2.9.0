# 组合规则 DSL（rules.json）

一份 rules.json 描述一次组合任务。脚本只认这个文件，不依赖对话上下文。

## 〇、数据源相关键

| 键 | 作用 |
|---|---|
| `sources` | `{TAG: xlsx路径}`。可能是本地路径，也可能直接被在线源清单覆盖 |
| `sources_config` | 在线源清单路径（`sources.config.json`）；不写时按 `--sources-config` > `build/sources.config.json` > `assets/sources.config.json` 找 |
| `source_ttl_hours` | 数据保鲜阈值，默认 2。超过则流水线中止，须先刷新在线文档（见 `sources.md`） |
| `data_source_desc` | 写进交付表「数据源」那一行的说明文字 |

价册在线实时更新，所以 `sources` 里的本地路径只是兜底；有在线清单时**以清单刷新后的缓存为准**。

### 主选品目录（2026-12-05 起默认启用）

- 默认读取 `assets/catalog/pool_catalog.json`；`--catalog <路径>` 指定其他本地目录，`--no-catalog` 才回退全量产品池。
- 目录决定选品范围，并按【品名】+【内配】提供 `产品分类`、`主场景标签`、`场景标签`、`新主场景标签`、`新场景标签`、`性质族`、`内含性质族`。
- 新规则优先用目录字段：`产品分类 = 糕点饼干`、`场景标签 含 下午茶`、`新场景标签 含 养生滋补`、`性质族 = 肉制品`、`内含性质族 含 坚果炒货`。
- `新场景标签` 来自 `assets/scenarios.preset.json` 的 30 个场景名，由 `scripts/fine_scene.py` 确定性重算；它是「该商品可参与此场景」的检索标记，不代表整套装已凑成。主场景/场景簇仍只读 `主场景标签` / `场景标签` / `产品分类`。
- 旧 `大类` 条件继续兼容；性质族去重和场景簇始终以目录分类为准，QC 逐行回目录复算。
- **坚果主导礼盒归类（2026-12-07 硬校验）**：`内含性质族` 只有坚果炒货（可带蜜饯果干）的礼盒，`产品分类`/`性质族` 必须填「坚果炒货」；填成「综合食品礼盒」会被 `apply` 阶段拦下。含肉/水产/烘焙等多族的真综合礼盒按综合礼盒归类。核验命令：`python -c "import sys;sys.path.insert(0,'scripts');import catalog_runtime as c,json;d=json.load(open('assets/catalog/pool_catalog.json',encoding='utf-8'));[c.validate_classification(r) for r in d['records'] if r.get('status')=='active']"`。
- 目录未登记或未完成重分类的商品不进入正式候选；在线金山文档只读，不做改动。
- **随价册更新 + 新 SKU 自动轻量分类（固定口径 42，2026-12-10 默认已开）**：目录随在线价册刷新。真正新增 SKU（`bridge_kind=='new'`）由 `auto_classify_new()` 用 `nature_map`/`scene_cluster` 现算回填分类、`review_status='自动通过'`、进目录 records、可被单品摘取；**不是一刀切设 active**——倍率 1.2~3.0、售罄 L0-4、身份歧义仍独立判定，倍率不达标 status=review（不进组合活跃池）。`identity_changed`/`ambiguous` 仍进「需复核」，三处守门判断逻辑零改动。条码去重保留规则见固定口径 31（P1658 同条码保留 20g*5、20g*10 进 removed_items）。写回内置基准须显式 `pool_catalog.py refresh --update-baseline`（原子写 + `.bak_刷新回写_时间戳` + 打印 sku_key 差集 + JSON/xlsx 同步）；单品摘取脚本 `build_single_pick.py` 内置该 refresh 前置。

## 最小示例

```json
{
  "name": "甜卿-米油调味组合方案",
  "sources": {
    "A": "E:/价册/甜卿品牌管理-2027春节特刊11.6新-3.xlsx",
    "B": "E:/价册/甜卿品牌管理-2026全年品价册11.6-2.xlsx"
  },
  "price": {
    "field": "代发价",
    "sum_min": 200,
    "sum_max": 230,
    "ratio_min": 1.9,
    "quote_ratio": 0.6
  },
  "category": {
    "slots": [
      {"name": "大米",   "match": ["产品分类 = 大米"], "count": 1},
      {"name": "食用油", "match": ["产品分类 = 食用油"], "count": 1},
      {"name": "调味品", "match": ["产品分类 = 调味品"], "count": 1}
    ],
    "exclude": ["品名 含 礼袋装赠品"]
  },
  "other": {
    "brand_tier": ["S", "A"],
    "max_sets": 8,
    "priority_brands": ["周黑鸭", "袋鼠先生", "特诺娜", "纽仕兰"]
  }
}
```

## 一、price 价格规则

| 字段 | 默认 | 说明 |
|---|---|---|
| `field` | `代发价` | 成本口径：`代发价` / `集采价` / `京顺代发价` |
| `sum_min` / `sum_max` | 0 / ∞ | Σ成本区间（元） |
| `market_sum_min` / `market_sum_max` | 0 / ∞ | Σ市场价区间（元），用于「市场价合计不得低于 X」这类门槛 |
| `ratio_min` | 0 | 市场价合计 ÷ 成本合计 的下限，即「套装倍率」 |
| `item_ratio_min` | 1.2 | **单件倍率下限**（市场价 ÷ 代发价），默认取 `assets/selection.json`；硬门槛，不参与放宽 |
| `item_ratio_max` | 3.0 | **单件倍率上限**，同上。与 `ratio_min`（套装倍率）是两个独立门槛，同时生效 |
| `quote_ratio` | 0.6 | 建议报价 = 市场价合计 × 该系数 |
| `round_to` | 5 | 报价向上取整粒度 |

毛利率由脚本算出：`(报价 − 成本) ÷ 报价`。要求「6 折报价仍有 8% 毛利」→ `ratio_min = 1.8`。

> **价格金额取显示值（固定口径 41，2026-12-10 默认已开）**：`field` 指定的成本列及其余三列金额（集采/代发/京顺/市场）在 products 里存的是金山/WPS 单元格显示值——按各格 number_format 用 `Decimal + ROUND_HALF_UP` 格式化（禁用 python `round()`），仅金额四列、仅数值格，其余数值列不动。上表的倍率/门槛/报价都读同一份显示值 products，自动一致；临界判定按显示值重算。`field` 本身不受影响。

## 二、category 品类规则

### slots（必选槽位）

每套必须从每个槽位取指定件数的产品。

```json
{"name": "坚果礼盒", "match": ["产品分类 = 坚果炒货", "品名 含 礼盒"], "count": 1}
{"name": "糖果或蜜饯", "any": ["产品分类 = 糖果巧克力", "产品分类 = 蜜饯果干"], "count": 1}
{"name": "搭配", "match": ["产品分类 不含 酒"], "count": 1, "count_max": 3}
```

| 键 | 说明 |
|---|---|
| `match` | 全部满足（AND） |
| `any` | 满足任一（OR），与 `match` 可同时使用（先 AND 再 OR 需拆成多个槽位） |
| `count` / `count_max` | 该槽位件数；`count_max > count` 时在区间内枚举 |
| `min_price` / `max_price` | 该槽位单价区间（按 `price.field` 口径） |
| `unit_price_max` / `unit_price_min` | **该槽位单位成本区间（2026-12-14，固定口径 66）**：按【规格】净含量折算成「元/L」或「元/kg」再卡。`unit_price_unit` 取 `kg` / `L` / `auto`（默认 auto：优先净重，无净重按容量）。规格解析不出的行按「无法核算」剔除并计数。用途：`unit_price_max: 20` + `unit_price_unit: "L"` = 「这瓶油每升不许超过 20 元」——同为 72 元，5L 桶装是 14.6 元/L，1L×2 礼盒是 72 元/L，只写 `max_price` 分不出来。 |
| `top` | 该槽位候选上限（默认取 `other.candidate_top`），按倍率降序截断 |
| `exclude_any` | 槽位级排除（满足任一即剔除），只作用于本槽位，不影响同套其他槽位；固定套的「周黑鸭常温款」就靠它排掉锁鲜 |
| `prefer` / `prefer_any` | 槽位内的软优先条件（同 `match`/`any` 语法），命中者排序靠前并加 0.30 分；**不排除**未命中的货 |

### 其余键

- `exclude`：全局排除条件，如 `["品名 含 坚果", "品名 含 瓜子", "大类 = 酒类"]`
- `unique_nature`：**套内同性质产品不重复（默认 `true`，2026-11-22 定、2026-11-25 升为最高优先级）**。
  一款产品按【品名】归到 23 个性质族之一（糕点/饼干、肉制品、坚果炒货、糖果巧克力、蜜饯果干、
  食用油、调味品、大米、面粉挂面、杂粮玉米、牛奶乳品、蛋品、水产、菌菇干货、滋补养生、冲调粥羹、
  方便速食、豆制品、蔬菜酱菜、茶叶、咖啡、饮料、糖蜜），**同一套里两件同族即整条组合作废；
  没有放宽轮次，凑不出就少出套数**。判定表在 `assets/nature.rules.json`，只改 json 不改脚本。
  写 `false` 才退回旧的 `unique_subcat`（只按大类字符串判），只能在用户明确要求时用，交付表与 QC 会写明「本次已关闭」。
- `unique_subcat`：旧的「同大类不重复」。`unique_nature` 为 `true` 时由性质族接管（判不出性质的行
  退回大类原值，所以不会比旧口径更松），只有把 `unique_nature` 关掉它才生效。
- `unique_scene`：**一个方案只服务一个场景（默认 `true`，用户 2026-11-24 定的最高优先级口径）**。
  一套方案里的商品必须落在该场景允许的场景簇内（`staple` 米面粮油 / `snack` 坚果糕点肉休食饮料 /
  `breakfast` / `tonic` / `fresh` / `convenience`），跨簇整套作废。判定表 `assets/scene.clusters.json`。
  只有用户明确要求「这次允许一套混场景」才写 `false`（等价 `--no-scene-cluster`），交付表会注明。
- `scenarios`：**场景列表**。写了就是「按场景出方案」，每块一套独立槽位结构（见下一节）。
  不写则沿用 `slots` 的单一结构，明细表「场景」列标为「综合」。

## 二B、场景规则 category.scenarios

组合是给某个场景用的，所以槽位应该有场景归属。两种模式同一套字段：

- **单场景多方案**：`scenarios` 写 3–6 块，每块服务一个使用场景（早餐 / 待客 / 送礼…），
  各自预算、各自配额。
- **多场景通用套**：只写一块（或干脆不写），靠 `pairing.hot_pairs` 撑结构——但**必须是同一场景簇内**
  的通搭（全休闲簇或全刚需簇），跨簇混装从 2026-11-24 起被最高优先级规则禁止。

```json
"category": {
  "unique_nature": true,
  "unique_subcat": true,
  "exclude": ["品名 含 赠品"],
  "scenarios": [
    {
      "name": "早餐主食",
      "scene": "家庭早餐/刚需囤货",
      "desc": "米面油打底，配玉米、牛奶、鸡蛋，一顿早餐齐活",
      "clusters": ["staple", "breakfast"],
      "max_sets": 2,
      "price": {"sum_min": 180, "sum_max": 240},
      "other": {"brand_tier": ["S", "A"]},
      "exclude": ["品名 含 辣"],
      "slots": [
        {"name": "大米", "match": ["大类 = 大米"], "count": 1},
        {"name": "面", "any": ["大类 = 挂面", "大类 = 小麦粉"], "count": 1},
        {"name": "食用油", "match": ["大类 = 植物油"], "count": 1}
      ]
    }
  ]
}
```

| 键 | 说明 |
|---|---|
| `name` | 场景名，写进明细表「场景」列，同一场景纵向合并 |
| `tier` | 工作表标签/分组档位，只填档位价或方案名（`100元`、`元旦礼包`），**不要带「档」**——渲染时自动补「档」生成 sheet 名（`100元档`）；同 tier 的多个场景合并到一张表，并作为品名唯一的作用域 |
| `scene` | 适用人群/场合（如「给爸妈的健康礼」），进「规则与校验」页 |
| `desc` | 一句话卖点，进「规则与校验」页 |
| `slots` | **必填**，语法同 `category.slots`（`match`/`any`/`count`/`count_max`/`min_price`/`max_price`/`prefer`） |
| `price` | 局部覆盖 `price`（`sum_min`/`sum_max`/`ratio_min`/`quote_ratio`/`round_to` 等），没写的继承全局 |
| `other` | 局部覆盖 `other`（如 `brand_tier`、`candidate_top`）；**粮油结构约束也写在这里**（见下条） |
| `other.staple_share_min` / `staple_share_max` | **粮油金额占比带（2026-12-14，固定口径 66）**：粮油件的 Σ`price.field` ÷ 本套 Σ，0–1 区间，缺省不判。粮油＝【产品分类】含 大米/面粉挂面/杂粮谷物/杂粮/食用油，或性质族属 大米/面粉挂面/杂粮玉米/食用油/粮油礼盒（可用 `other.staple_natures`、`other.staple_class_words` 覆盖）。**调味品、豆制品、酱菜不算粮油**，否则「海天调味礼盒」会把占比冲高。 |
| `other.staple_count_min` / `staple_count_max` | **粮油件数占比带**（同上）：粮油件数 ÷ 本套件数。**「实惠粮油为主」用这个**——粮油单价低，金额占比天然上不去，用金额卡会直接把实惠套卡死；「品质粮油为主」才用金额口径。写 `staple_count_max: 0` 即「这套完全不放粮油」。 |
| `exclude` | 场景专属排除，与全局 `exclude` 叠加 |
| `max_sets` | 该场景最多出几套；不写则取 `other.max_sets` |
| `hot_pairs` | 覆盖全局 `pairing.hot_pairs`（只对这块场景生效） |
| `clusters` | **场景簇（最高优先级，2026-11-24）**：该场景允许出现的品类簇。取值 `staple` / `snack` / `breakfast` / `tonic` / `fresh` / `convenience`（见 `assets/scene.clusters.json`）；不写就按 `scene_map` 关键词自动判定，仍判不出则「同一套只能一个簇」；写 `["*"]` = 显式豁免（会被披露） |

行为要点：

- 场景之间**互不影响**：某场景凑不出组合只会少出该场景的方案并在「规则与校验」点名，
  不会拖垮其它场景。命令行会打印每个场景的「过门槛 N 个 / 配额 M / 本版 K 套」。
- 每个场景的价格区间就是它自己的档位，所以**跨场景允许复用同一个牛奶、同一瓶油**
  （见 `other.name_unique_scope` 的 `auto` 口径）。
- **每块场景都要过场景簇闸门**：`clusters` 里没有的品类在候选阶段就被剔掉，槽位被剔空时该场景跳过并点名
  （`meta.scene_cluster.skipped`）。所以写槽位前先想清楚「这套到底给哪个场景」——
  米面粮油和坚果糕点肉休食饮料不能放同一套（QC ⑨ 会判不通过）。
- 场景数建议 3–6，每个场景 1–3 套；场景模板见 `references/scenarios.md`，
  可直接复制的 JSON 块见 `assets/scenarios.preset.json`。

## 二B2、场景簇 category.scenarios[].clusters（最高优先级，2026-11-24）

用户原话：**「一个方案应用一个场景的优先级提高到最高，比如米面粮油、坚果糕点肉休食饮料等」**。

一套方案只能是「一个时刻要用的东西」。米面粮油、调味是厨房刚需；坚果、糕点、肉休食、饮料是休闲待客。
混在一套里，既不像囤货也不像礼盒，等于拿两个场景的货拼一箱。

| 簇 key | 中文 | 含哪些性质族 |
|---|---|---|
| `staple` | 米面粮油·厨房刚需 | 大米、面粉挂面、杂粮玉米、食用油、调味品、豆制品、蔬菜酱菜 |
| `snack` | 坚果糕点肉休食饮料·休闲待客 | 坚果炒货、烘焙面点、糖果巧克力、蜜饯果干、肉制品、饮料、茶、咖啡、糖蜜 |
| `breakfast` | 牛奶鸡蛋冲调·早餐营养 | 乳制品、蛋品、冲调粥羹 |
| `tonic` | 滋补养生 | 滋补养生 |
| `fresh` | 生鲜水产菌菇干货 | 水产、食用菌干货 |
| `convenience` | 方便速食 | 方便速食 |

每个场景块加一行 `clusters`（多个簇 = 这个场景本身就要跨，例如早餐米面油 + 奶蛋）：

```json
{"name": "年货待客", "scene": "春节待客", "clusters": ["snack"], "slots": [...]}
{"name": "早餐主食", "scene": "家庭早餐", "clusters": ["staple", "breakfast"], "slots": [...]}
{"name": "厨房刚需", "scene": "家庭日常", "clusters": ["staple", "fresh"], "slots": [...]}
```

判定顺序：① 场景块显式 `clusters` → ② `assets/scene.clusters.json` 的 `scene_map` 关键词
（早餐/厨房/待客/送礼/长辈/儿童/办公室/夜宵/火锅/露营/养生/海派…）→ ③ 都没命中按
`default_mode: single` 执行（同一套只能一个簇）。写 `["*"]` 是彻底豁免，会在交付表披露。

行为与排错：

- 不属于本场景的品类**在候选阶段就被剔除**；某槽位因此清空 → 该场景跳过并在命令行、
  `meta.scene_cluster.skipped`、说明页三处点名，不拿别的场景的品类硬凑。
- 想加新场景模板 / 改某品类归属：只改 `assets/scene.clusters.json`（`scene_map` 加一条，
  或把性质族挪到别的簇），**不改脚本**。
- 自查：`python scripts/scene_cluster.py --name 年货待客` / `--prod 品名` / `--pool build/products.jsonl`。
- 固定套与藏书阁条目是本规则唯一的两类例外：它们必须自带 `clusters` 声明
  （F02 油+大米+坚果+牛奶 = `["staple","snack","breakfast"]`），声明会被交付表逐条披露。

## 二C、热门搭配 pairing

给「一套覆盖多个场景」的通用套加分：a 组、b 组各至少一款同时出现，即命中。

```json
"pairing": {
  "enabled": true,
  "bonus": 0.10,
  "cap": 0.20,
  "hot_pairs": [
    {"label": "大米+食用油", "a": ["大类 = 大米"], "b": ["大类 = 植物油"]},
    {"label": "牛奶+坚果", "a": ["大类 含 乳制品"], "b": ["大类 = 坚果"]}
  ]
}
```

| 键 | 默认 | 说明 |
|---|---|---|
| `enabled` | `true` | 关掉后整份不加搭配分 |
| `bonus` | 0.10 | 每条命中的加分 |
| `cap` | 0.20 | 单套搭配加分上限，防止搭配项独霸 |
| `hot_pairs[].a` / `b` | — | 两个条件组，组内 AND；两组各至少一款同现即命中 |
| `hot_pairs[].label` | 自动拼 | 命中后在 `combos.json` 的 `sets[].hot_pairs` 与本套说明里展示 |

> 搭配是**加分项**，不要写成 `prefer` 硬度；写成硬约束后候选会塌成一两套。
> QC 会按条款复算每套命中，声明与复算不一致直接判失败。


## 三、other 其他规则

| 字段 | 默认 | 说明 |
|---|---|---|
| `brand_tier` | `["S","A","B",""]` | 只保留这些品牌评级；`""` 表示无评级也放行 |
| `require_image` | `true` | 必须有产品图（否则无法出明细表） |
| `require_link` | `false` | **默认不要动**：礼品渠道选品不看链接、不核京东/淘宝有货（见「五C」的 `links`）。只有用户当次点名「必须有链接」才写 `true` |
| `brand_unique_in_set` | `true` | **同一方案内品牌不重复**（按归一化品牌名判定：全角/半角、空格、`A/B` 多品牌单元格拆开比对） |
| `name_unique_in_set` | `true` | 同一方案内品名不重复 |
| `name_unique_across_sets` | `true` | **同一档位（本次运行）内品名不重复**；同品名不同规格也算重复 |
| `name_unique_hard` | `true` | **（2026-11-25 最高优先级）** 同一档位品名/单品唯一不放宽：`true` 时 `reuse_fallback` 对品名/单品整条失效，配额不足只少出套数（记 `reuse.shortfall`）。只有用户明确要求才写 `false` |
| `name_max_reuse` | 1 | 同一品名最多出现在几套里；1 = 档位内唯一 |
| `item_max_reuse` | 1 | 同一单品最多出现在几套里；1 = 跨套唯一 |
| `brand_max_sets` | 2 | 同一品牌最多出现在几套里 |
| `max_sets` | 8 | 输出方案数；**写了 scenarios 时是"每个场景"的上限** |
| `max_sets_total` | 0 | 总套数硬上限，0 = 不限（多场景一次出几十套时才需要卡） |
| `name_unique_scope` | `auto` | 品名/单品去重的作用域：`auto` = 多场景走 `scenario`（同场景内唯一）、单场景走 `run`；也可显式写 `run`（整份唯一）或 `scenario` |
| `candidate_top` | 60 | 每个槽位按倍率取前 N 个候选（控制组合爆炸） |
| `priority_brands` | `[]` | 加分品牌（高提成/主推），最多 +0.15 分 |
| `ratio_cap` | 3.5 | 打分时倍率的封顶值，防止极端高倍率独霸 |
| `min_items` / `max_items` | 0 / 99 | 单套总件数区间 |
| `max_eval` | 3000000 | 枚举上限，触顶会告警并建议收窄 |
| `brand_allow` | 取自 `selection.json` | **可识别品牌白名单**（硬过滤）。写空数组 = 不过滤；固定套锚点品牌自动追加 |
| `mark_field` / `mark_prefer` / `mark_mode` | `备注` / `["独家","入仓"]` / `tier` | **四档优先**。`tier`=双标签→仅独家→知名品牌→其他逐档补齐；`score`=只加分；`[]`=关闭 |
| `gift_only` | `true` | **2026-12-05 起默认开（2026-12-09 追加单字「礼」）**：品名含礼盒/礼袋/提篮/礼包/福袋/礼才进候选，单字「礼」覆盖品名只写「XX礼」的真礼盒；本次要散装/刚需品写 `false` |
| `dual_first_sets` | 2 | **2026-12-05 起默认开**：同一档位/Sheet前两套非固定方案必须全部【独家】+【入仓】，第三套起释放其他四档；不够少出套数 |
| `dual_brand_tier_first` | `true` | **2026-12-05 起默认开**：四档优先级不变；第0档【独家】+【入仓】内部先按品牌知名度 S＞A＞B，同级内再比倍率/价格/搭配条件。本次关闭写 `false` |
| `mark_first` | `true` | 同一档位跨方案挑选时逐档比较件数（双标签→仅独家→知名品牌→其他），同档再比评分 |
| `mark_weight` | 0.30 | 第 0 档「独家+入仓」件数在套内评分里的权重；整套均为双标签另 +0.05 |
| `nature_hard` | `true` | **（2026-11-25 最高优先级）** 性质族去重没有放宽通道；`true` 时凑不出就少出套数，不许混性质 |
| `reuse_fallback` | `true` | 只影响**品牌跨套上限**是否按轮次放宽；品名/单品复用已由 `name_unique_hard` 关闭 |
| `reuse_relax_from` | 3 | 放宽到第几轮开始放宽品牌跨套上限（前 3 轮严格） |
| `name_max_reuse_fallback` / `item_max_reuse_fallback` | 2 / 2 | 放宽后同一品名/单品最多出现几套；`name_unique_hard=true` 时不生效 |
| `fixed_sets_price_follow` | `true` | **固定套预算跟随本次任务档位（2026-12-09 拍板，2026-12-13 强化；见 SKILL 固定口径 34）**：默认开，rules 不写即跟随；每个有 tier+price 的档位各展开一组固定套，预算=该档位区间。写 `false` 才回退 json 原配置价（F01-F03 已删 `price`，此时继承 `rules.price` 全局预算）。**F01-F03 不设独立预算**，说明页写「本档预算」而非「该套预算」 |
| `fixed_sets_merge_tier` | `true` | **固定套并入哪张工作表（2026-12-10，见 SKILL 固定口径 38）**：只管工作表归属、**不改预算**；`true`=并入对应档位表，`false`=回退独立「固定套」档。与 `fixed_sets_price_follow`（只管预算是否跟随档位）正交解耦——后者写 `false` 不再必然导致独立档 |
| `fixed_sets_sheet_map` | `{}` | 固定套并入工作表显式映射（`fixed_id → 档位标签`，如 `{"S01":"500","F01":"300"}`），**优先于自动派生**；缺省时按「固定套 json 价中点 → 档位标签数值距离」最小者派生（不是价区间距离）。非数字 tier（如「元旦礼包」）必须在此显式指定 |
| `slot_cond_normalize` | `true` | **品类槽位条件自动纠正（2026-12-10，见 SKILL 固定口径 39）**：品类字段（产品分类/大类/性质族/内含性质族）的条件 `=` 0 命中降级 `含`、查 `assets/slot_alias.json` 别名、`在` 逐值处理；按未过滤全活跃池统计，scope 探测型 clause 豁免。改 `false` 关闭自动纠正 |
| `dead_slot_guard` | `abort` | 自动纠正后仍真死的品类条件如何处置：`abort`=中止整轮（退出码 6）、`warn`=告警放行、`off`=关闭闸门退回告警。CLI `--dead-slot-guard abort\|warn\|off` 覆盖本次；偏窄大类（非零命中）只 warn 不扩写 |
| `excel_compat_copy` | `false` | **交付文件口径（2026-12-10，见 SKILL 固定口径 40）**：默认只出一份 WPS 主文件（DISPIMG 单元格内嵌图），**不生成 Excel 兼容版**；写 `true` 才额外生成「（Excel兼容版）.xlsx」（openpyxl 锚定图、微软 Excel 可显示）。接收方用微软 Excel 打开看图时才写 true；关闭时说明页/汇报披露「Excel 打开可能不显示图片」 |

打分公式：

```
score = 0.50 × min(倍率/ratio_cap, 1)
      + 0.20 × 品牌层级均值(S=1.0 / A=0.8 / B=0.5)
      + 0.15 × 贴近价格区间中值
      + 0.15 × 优先品牌占比
      + 0.30 × 槽位 prefer / 春节首选层命中占比（仅在该槽位写了 prefer，或春节限定生效时加）
      + min(0.10 × 热门搭配命中条数, 0.20)（仅配了 pairing.hot_pairs 时加）
      + mark_weight × 套内独家+入仓双标签件数占比（默认 0.30；整套双标签再 +0.05）
```

而**跨方案挑选**（同一档位出几套）先按「双标签件数多 → 仅独家件数多 → 知名品牌件数多
→ 其他件数少 → score 高」排序（`mark_first`），所以高档位更多的套会优先入选，即使倍率略低。
用户 2026-12-05 明确的四档顺序是选择主键；原有品牌覆盖、场景、性质族、品名唯一等规则继续生效。

> `name_unique_across_sets` / `name_unique_hard` / `item_max_reuse` / `category.unique_nature` 是硬约束，
> 脚本**不会**在放宽轮次里松掉；档位内可选品名不够时只会少出方案，不会偷偷放重复品名。
> 方案数不足请看「调参经验」。

## 四、过滤表达式

格式：`字段 运算符 值`，运算符：`=` `!=` `<` `<=` `>` `>=` `含` `不含` `在`

```
大类 = 大米
大类 含 油
品名 含 坚果
品名 不含 赠品
品牌 在 鲁花,海天,李锦记
备注 含 独家定制
代发价 <= 140
市场价 >= 60
```

数值字段（集采价/代发价/京顺代发价/市场价/倍率）走数值比较，其他字段走字符串比较。

> **品类条件的自动纠正与自查（2026-12-10，固定口径 39）**：品类字段的条件写错取值（如 `产品分类 = 肉制品`，价册实为「肉制品卤味」）会造成全池 0 命中死槽；默认 `other.slot_cond_normalize=true` 会自动按 `assets/slot_alias.json` 纠正（`=` 降级 `含`、别名改写、`在` 逐值处理），详见 `references/schema.md` 第八节与本节 `other` 表。写规则前先跑 `python scripts/slot_cond.py --check <rules.json>` 自查（只打印、不改文件）；剩余真死条件由 `other.dead_slot_guard`（默认 `abort`，退出码 6）处置，CLI `--dead-slot-guard abort|warn|off` 覆盖本次。

## 五、seasonal 春节限定优先规则

默认档案在 `assets/seasonal.chunjie.json`，**活动期内自动生效**，rules.json 不用写也能吃到。
日期判定用 `--today`（或环境变量 `COMBO_TODAY`，默认取系统当天）。

两条铁律：

1. **品类出现才优先**：只有该品类真的出现在槽位里（槽位候选里该品类占比 ≥ `min_share`，
   默认 0.5）才强制首选款；占比不足或没出现，该组完全不干预。
2. **每组只有两层**：指定款 → 其他品牌或标品，不存在中间层。

```json
"seasonal": {
  "enabled": true,
  "name": "春节限定选品优先规则（2027 春节）",
  "window": {"start": "11-15", "end": "02-28"},
  "mode": "strict",
  "attach": "category_present",
  "min_share": 0.5,
  "groups": [
    {
      "name": "牛奶/乳制品",
      "category": "牛奶乳制品类",
      "scope": {
        "category_any": ["大类 含 乳制品", "大类 含 乳粉"],
        "member_any": ["品名 含 纯牛奶"],
        "not_any": ["品名 含 麦片", "品名 含 咖啡"]
      },
      "tiers": [
        {"label": "纽仕兰 独家定制", "brands": ["纽仕兰"], "require_any": ["备注 含 独家定制"]},
        {"label": "其他品牌或标品", "brands": []}
      ]
    }
  ]
}
```

| 键 | 说明 |
|---|---|
| `enabled` | `false` 关闭；也可用命令行 `--no-seasonal` |
| `window.start` / `end` | `MM-DD`，支持跨年（11-15 ~ 02-28）；不在窗口内自动不生效 |
| `attach` | `category_present`：**该品类出现在槽位里才触发**（当前唯一支持的口径） |
| `min_share` | 槽位内该品类占比达到多少才算「出现了」。按品类建槽时接近 1；「任意搭配件」这类混合槽只有个位数百分比，不会触发 |
| `mode` | `strict`（默认）：触发后组内只要有首选货就只能选首选；`score`：只加分不强制；`off`：关闭 |
| `groups[].scope.category_any` / `category_all` | 品类归属的大类口径（OR / AND） |
| `groups[].scope.member_any` | 品类字段不可靠时按品牌/品名补入（沃隆礼盒归在「果类加工品」、周黑鸭常温款归在「方便食品」） |
| `groups[].scope.not_any` | 剔掉跨品类误命中（鸭蛋、坚果麦片、坚果风味咖啡），免得误触发把槽位锁死 |
| `groups[].min_share` | 按组覆盖全局阈值 |
| `groups[].tiers` | 按顺序分层，**第 1 层是首选，第 2 层是「其次」**，只有这两层 |

每个 tier 可用条件：

- `brands`：品牌白名单（空数组 = 不限品牌，即兜底层）
- `require_any` / `require_all`：附加门槛，如 `备注 含 独家定制`、`品名 含 常温`
- `exclude_any`：命中即不算该层，如排除 `锁鲜 / 冷藏 / 冷链`

行为要点：

1. **触发判定在收敛之前**：先算槽位内各品类占比，达标的组才参与收敛；收敛又发生在 top-N 截断之前，
   否则首选款因倍率偏低被截掉，规则等于白写。
2. **首选层凑不出组合会自动回退**：该槽位退回全量候选，并在 `combos.meta.seasonal` 与「规则与校验」页标注回退原因。
3. **整套一格都出不来时自动降级**为 `score(auto)` 加分模式重算，不会让限定规则把方案打成 0 套。
4. 交付表「规则与校验」第四段会逐组打印「该品类占该槽位多少 / 首选是谁 / 可用几款 / 是否回退 / 是否未触发」，
   QC 另外复核首选层命中率（只统计真正触发的项）。

默认档案里已配好四组（依据 2026-11-16 价册实测归类）：

| 组 | 首选（第 1 层） | 其次（第 2 层） |
|---|---|---|
| 牛奶/乳制品（大类含乳制品/乳粉/液体乳） | 纽仕兰 + 备注含独家定制 | 其他品牌或标品 |
| 坚果（大类含坚果/果仁；四家品牌与品名含坚果补入） | 美荻斯 / 沃隆 / 姚生记 / 洽洽 + 备注含独家定制 | 其他品牌或标品 |
| 油类（大类含植物油/食用植物油脂/粮油礼盒） | 特诺娜 + 备注含独家定制 | 其他品牌或标品 |
| 肉类休食（大类含熟肉制品/肉及肉制品/腌腊肉制品/牛肉制品） | 周黑鸭，且排除锁鲜/冷藏/冷链（即常温款） | 其他品牌或标品 |

> 价册里**没有「常温」字样**，所以「常温款」用排除法判定：`品名/规格/备注 含 锁鲜|冷藏|冷链|冷冻` 的都算非常温。
> 按用户 2026-11-16 口径，「其次」就是其他品牌或标品，**周黑鸭锁鲜不再单列中间层**。
> 新增品牌或活动换季时只改这个 json，不要改脚本。

## 五B、fixed_sets 春节固定套（用户 2026-11-22 要求；2026-12-13 修正预算/件数）

限定优先解决的是「这个槽位该优先选谁」，**不保证一定出套**；固定套解决的是「春节必须各有 1 套」。
两者都在 `assets/seasonal.chunjie.json`，都在活动窗口内生效，但固定套多一道主题闸门。
**F01-F03 只锁锚点：不设独立预算（跟随本次任务档位）、不默认 4 件（按预算实测决定件数）。**

```json
"fixed_sets_enabled": "auto",
"fixed_sets": [
  {
    "id": "F01",
    "name": "春节·周黑鸭常温套",          // 进明细表「场景」列，别随意改名
    "scene": "年货待客/走亲访友",
    "desc": "一句话卖点",
    "max_sets": 1,
    "count_mode": "dynamic",              // 2026-12-13 起 F01-F03 都写
    // 不写 price：预算跟随 rules 的档位/全局预算，没有该套独立价
    "anchor": {
      "role": "肉休食",                    // 锚点槽位名（明细表「角色」列）
      "match": ["品牌 = 周黑鸭"],          // AND；也可写 any（OR）
      "exclude_any": ["品名 含 锁鲜", "备注 含 冷藏"],  // 只作用于锚点槽位
      "note": "给人看的判定说明"
    },
    "slots": [                            // 锚点以外的配品槽，语法同 category.slots
      {"name": "坚果", "match": ["大类 含 坚果"], "count": 1},              // 基础件
      {"name": "糕点", "any": ["大类 = 糕点"], "count": 0, "expand_count": 1}, // 按需件
      {"name": "饮料", "any": ["大类 含 饮料"], "count": 0, "expand_count": 1}  // 按需件
    ]
  }
]
```

| 键 | 说明 |
|---|---|
| `fixed_sets_enabled` | `"auto"`（默认）：rules 名称/场景文字含「春节/新春/年货/年礼/过年/年味/拜年」才追加；`true` 强制；`false` 关闭 |
| `fixed_sets[].id` | `F01`，写进 `combos.json` 的 `sets[].fixed_id` 与 QC 报告 |
| `fixed_sets[].name` | 场景名，交付表「场景」列照写；建议带「春节·」前缀 |
| `fixed_sets[].anchor` | 锚点：`role` 槽位名 + `match`/`any` 锁定指定款 + `exclude_any` 排除 |
| `fixed_sets[].count_mode` | `"dynamic"`：基础件（锚点+第一配品，2 件）实测出套就用 2 件，0 套才按 `expand_count` 逐级加配品，能出套就停；**没有默认件数** |
| `fixed_sets[].slots` | 锚点之外的配品槽：`count=1` 是基础件，`count=0 + expand_count=1` 是按需件，按槽位顺序逐级启用 |
| `fixed_sets[].price` | **F01-F03 不写**：预算跟随任务档位（口径 34），无档位可跟随时继承 `rules.price`；S01/B 组仍可写 legacy 价 |
| `fixed_sets[].max_sets` | 默认 1；一般不要改大，固定套是「占位」不是「多出」 |

行为要点：

1. **排在主场景之前**：固定套先占配额和品牌名额，主场景随后再挑，避免固定套被品牌去重吃掉；2026-12-13 起跨套品名/单品唯一不覆盖固定套（每个 fixed_id+tier 自成一组），固定套按主品当普通方案做。
2. **预算与件数**：预算=所在档位的 `sum_min/sum_max`（说明页写「本档预算（跟随本次任务档位）」，不再写「该套预算」）；件数按 SKILL 固定口径 58 的静态+实测两级判定，锚点硬要求与 Σ市场价门槛不豁免。
3. **锚点预检**：开跑前先算锚点有没有候选；缺货 → 跳过并在命令行 / `meta.seasonal.fixed_sets` / 「规则与校验」第四段三处披露；跟随预算下凑不出 → QC 判不通过，调任务档位预算/槽位后重跑，**不许给 F01-F03 补回独立 `price`**。
4. **主题闸门**：非春节任务不追加，避免把礼盒塞进早餐、日常刚需方案。判断只看 rules 文字，不看价册品名。
5. 命令行 `--fixed-sets` / `--no-fixed-sets` 只覆盖本次运行，不改 json 里的 `auto`。
6. 固定套只锁锚点主品（品牌不许换）；套内品名/单品/品牌唯一、跨套品牌唯一、倍率、场景簇、性质族、Σ市场价门槛全部照旧，只有跨套品名/单品唯一不覆盖固定套（SKILL 固定口径 58B）。出现冲突时先改锚点/档位预算/按需配品槽，不要关去重开关。

## 五C、selection 全局选品口径（用户 2026-11-22 / 11-23 定，默认生效）

配置在 `assets/selection.json`，**不用写进 rules.json**；rules 里写同名键（如 `other.brand_allow`、
`price.item_ratio_min`、`low_ratio`）可覆盖本次，交付表会照实写明实际口径。

```json
{
  "item_ratio": {"min": 1.2, "max": 3.0},
  "brands": {
    "include_house": true,
    "allow_recognized": ["江中", "上海牌", "姚生记", "沃隆", "..."],
    "allow_house": ["特诺娜", "美荻斯", "穗格氏", "鲜记", "天地粮人甄制", "知味轩", "小沪同学"],
    "shanghai": ["上海牌", "邵万生", "立丰", "阿明", "大白兔", "光明满元气", "读酥世家", "小沪同学", "山林"]
  },
  "links": {"require": false, "verify_public_platform_stock": false},
  "marks": {
    "field": "备注", "prefer": ["独家", "入仓"], "mode": "tier",
    "tiers": [
      {"level": 0, "key": "exclusive_warehouse", "label": "【独家】+【入仓】双标签"},
      {"level": 1, "key": "exclusive_only", "label": "仅【独家】"},
      {"level": 2, "key": "known_brand", "label": "知名品牌"},
      {"level": 3, "key": "other", "label": "其他合适搭配"}
    ],
    "tier_ok": ["S", "A"], "known_mode": "allow_or_tier"
  },
  "low_ratio": {"soft_floor": 2.0, "brand_first": true, "alt_sets": 2}
}
```

| 段 | 作用 | 落地位置 |
|---|---|---|
| `item_ratio` | 单件倍率区间，低于下限没利润、高于上限卖不动 | `build_candidates` 硬过滤（不改 `price.ratio_min`） |
| `brands.allow_recognized` / `allow_house` | 白名单品牌；2026-12-05 起所有含【独家】产品的品牌全部放行，并纳入有地方特色或线下老店背景的品牌。`allow_recognized` 99→110；放行不改变原 S/A/B/未评级 | `build_candidates` 硬过滤（归一化比对）；主选品目录「品牌白名单」表显示独家款数、放行依据与来源；逐品牌依据见 `assets/brand_whitelist_2026_12_05.json` |
| `brands.shanghai` | 上海本地品牌，供「上海品牌套」锁品牌用；自动进白名单 | `assets/fixed.sets.json` 的槽位 `品牌 在 …` |
| `links` | **选品不看链接**：不要求有链接、不核京东/淘宝有货 | `other.require_link`（仅 `require:true` 才筛） |
| `marks.tiers` | **四档优先**：独家+入仓 → 仅独家 → 知名品牌 → 其他合适搭配 | `slot_candidates` 里逐档收敛再 top-N，`pick_sets` 逐档比较，退层留痕 |
| `top_priority.dual_brand_unique` | **默认开**：选中双标签产品后，同档位后续方案跳过该品牌 | `dual_brand_scope=auto`：有 tier 按 Sheet，否则按套餐场景；固定套豁免 |
| `top_priority.dual_brand_tier_first` | **默认开**：第0档双标签内部先按品牌等级 S＞A＞B，同级再比性价比 | `dual_brand_tier_key` 同时接入候选截断与跨方案挑选；四档顺序与全部硬门槛不变 |
| `low_ratio` | **低倍率兜底**：可达倍率 < 2.0 时品牌优先排序 + 尽量出 2 套 | `apply_low_ratio` / `pick_sets`，写进 `meta.selection.low_ratio` |

四档的判定与退让：

| 档 | 判定 | 什么时候用 |
|---|---|---|
| 0 独家+入仓 | `备注` 同时含【独家】和【入仓】 | 槽位里双标签款 ≥ 该槽位件数 → **只用这一档** |
| 1 仅独家 | `备注` 含【独家】但不含【入仓】 | 双标签不够件数，但 0+1 档够件数 → **用这两档** |
| 2 知名品牌 | 品牌在白名单内，或评级 ∈ `tier_ok`（默认 S/A）；`known_mode` 可选 `allow_only` / `tier_only` | 前两档不够，累计到本档够件数 → **用 0~2 档** |
| 3 其他合适搭配 | 以上都不满足，但能通过本次场景、预算与槽位条件 | 前三档都不够件数才纳入 |

> 只有【入仓】而没有【独家】的产品不因入仓标签直接升档，按知名品牌或其他合适搭配处理。
> 白名单已经硬过滤过，所以第 3 档通常只在槽位被放宽时出现；把
> `marks.known_mode` 设成 `tier_only` 可以让「只认 S/A 评级」更严，但会压缩候选，改前先小样本验证。

低倍率兜底的边界：只改排序与出几套，**不动** `item_ratio` 与 `price.ratio_min`；固定套不参与；
默认出 2 套，但只在「存在品名不冲突的第二套」时才多出，不为凑数放宽复用。

固定套锚点品牌（`品牌 = 周黑鸭` 这类）会被自动追加进白名单，命令行打印
「另加固定套锚点品牌 …」，不会因为「认不出」被误杀。

**品类里只有白牌**（A 册实测：海水产品、淡水产品、食用菌、其他农副食品、巧克力、代用茶、
冲调和罐头类、豆制品、农副食品 9 个大类，白名单内 0 款）→ 该槽位**回退到全品牌候选**，
不把整个任务打成 0 套。留痕三处：命令行 `[warn]`、`meta.selection.mark_slots.brand_relaxed`、
说明页第四段/QC 的 `⑬ 选品口径`。汇报时必须点名「哪个品类只有白牌可选」，不许说成「已按白名单执行」。

## 五C2、性质族（category.unique_nature，2026-11-22 定，**2026-11-25 升为最高优先级、无兜底**）

同一个方案里不放同性质的产品，配置在 `assets/nature.rules.json`（含 `priority: "top"`），**不用写进 rules.json**。
这条与「一个方案只服务一个场景」同级：**没有放宽轮次**，凑不出就少出套数；
`category.unique_nature: false` 只在用户明确要求时才写，交付表与 QC 会写明「本次已关闭」。

```json
{
  "families": [
    {"key": "食用油", "label": "食用油", "kw": ["植物油", "橄榄油", "..."], "none": ["酱油", "蚝油", "油焖"]},
    {"key": "烘焙面点", "label": "糕点/饼干/烘焙面点", "kw": ["糕", "饼", "曲奇", "酥", "蛋卷", "..."]}
  ],
  "class_map": {"焙烤食品": "烘焙面点", "糕点": "烘焙面点", "营养保健食品": "滋补养生"},
  "class_contains": [["焙烤", "烘焙面点"], ["肉", "肉制品"]],
  "fallback_prefix": "品类:"
}
```

| 阶段 | 规则 | 说明 |
|---|---|---|
| 1 | `families[].kw` 命中【品名】 | 按数组顺序，**第一条命中即定族**；`none` 里的词命中则跳过该族（防「油焖笋」被判食用油） |
| 2 | `class_map[大类]` | 大类先清掉换行与空格再比（`焙、炒加工\n坚果及果仁` 与单行同键） |
| 3 | `class_contains` | 按子串兜住新出现的大类 |
| 4 | `fallback_prefix + 大类` | 判不出就退回大类原值，**不会比旧的同大类不重复更松** |

要点：

- **为什么要按品名**：价册大类会错分——「阿明猪肉脯礼盒」挂 `焙烤食品`、
  「国济堂步步糕升燕窝阿胶礼盒」挂 `营养保健食品`（实为阿胶糕）。只看大类判不出这两类重复。
- **主食分三族**（`大米` / `面粉挂面` / `杂粮玉米`）：早餐、厨房刚需本来就要求米+面+玉米同套，
  合成一族会把这类场景打成 0 套。要更严也别合并，改用槽位控制件数。
- 想加严/放宽只改这个 json；改完用 `python scripts/nature_map.py --pool build/products.jsonl --name 关键词`
  看「品名判定 X/Y 件」覆盖率与抽查结果。

## 五D、fixed.sets.json 常驻固定套

与 `seasonal.chunjie.json` 的 `fixed_sets` 结构完全一致，唯一区别是**没有春节主题闸门**：
`enabled`（默认 `true`）就每次生成方案都出。当前只有一条 `S01 上海品牌套`：

```json
{
  "enabled": true,
  "sets": [{
    "id": "S01", "name": "上海品牌套", "max_sets": 1,
    "price": {"sum_min": 200, "sum_max": 400},
    "anchor": {"role": "海派主品", "match": ["品牌 = 上海牌"]},
    "slots": [
      {"name": "海派咸鲜", "match": ["品牌 在 阿明,邵万生,立丰,山林,光明满元气"],
       "any": ["大类 含 坚果", "大类 含 熟肉制品", "大类 含 肉及肉制品"], "count": 1},
      {"name": "海派甜口", "match": ["品牌 在 大白兔,读酥世家"],
       "any": ["大类 = 焙烤食品", "大类 = 糕点", "大类 = 罐头"], "count": 1}
    ]
  }]
}
```

- **为什么用 `品牌 在` 硬锁而不是 `prefer`**：软优先会被倍率打分挤掉，出出来就不是「一套上海品牌」了。
- 锚点缺货 → 跳过并在 `meta.fixed_always` 与说明页点名，**不许换别的上海品牌顶替**。
- 临时跳过：`gen_combo.py --no-always-sets`（只覆盖本次，不改 json）。

## 六、五种常见任务的写法

**① 指定品类组合（米+油+调味）**：三个 `count: 1` 槽位，`price.sum_max` 设上限。

**② 主品 + 若干搭配件**：一个主品槽位 + 一个 `count: 2, count_max: 3` 的搭配槽位。

**③ 单品逐档位（不同价格带）**：跑多次，每次改 `sum_min/sum_max` 并把 `category.slots` 设为
`[{"name":"任意","match":[],"count":1}]`，用价格区间当档位。

**④ 单场景多方案（最常用）**：`category.scenarios` 写 3–6 块，每块一个使用场景 + 自己的预算，
`other.max_sets` 设成「每场景几套」（一般 2–3）。模板抄 `references/scenarios.md`。

**⑤ 多场景通用套**：只写一块（`scene_name`/`scene`/`scene_desc` 描述它想覆盖的场景），
**在同一簇内**做 6 件套——全休闲簇（坚果 + 糕点 + 肉休食 + 糖巧 + 茶/咖啡 + 饮料，`clusters: ["snack"]`），
或全刚需簇（大米 + 油 + 调味 + 杂粮 + 菌菇，`clusters: ["staple","fresh"]`），配 `pairing.hot_pairs`
让搭配同现的组合排前面。旧的「2 刚需 + 2 零食 + 1 饮 + 1 甜」混簇结构已作废。

## 七、调参经验

- 组合数爆炸（枚举 > 10 分钟）：降 `candidate_top`（60 → 30）、收窄 `sum_max`、提高 `ratio_min`。
- 某个槽位候选太少：放宽 `brand_tier`（加 `"B"` 或 `""`）、去掉 `max_price`。
- 方案数不足：先降 `ratio_min`，再把 `item_max_reuse` 调到 2，最后才放宽 `brand_max_sets`
  （脚本会自动做一轮放宽，并写入 QC 的 warnings）。
- **方案数被「品名唯一」压住**：这是硬约束，只能在价册里换品名（换规格不算）、拆成多个档位分别出表，
  或经用户确认后显式写 `"name_unique_across_sets": false`。
- **某个场景一套都出不来**：看该场景那行「过门槛 N 个」。N=0 就放宽该场景预算（`price`）或
  换更宽的条件；N>0 但出不来，多半是同场景内品名/单品去重卡住——该场景可选品名不够，
  减 `max_sets` 或换品类结构，**不要**去动 `name_unique_across_sets`。
- **想提高场景间的区分度**：每个场景至少换掉 1–2 个品类，或把预算区间拉开；
  5 个场景全写成「米+油+奶+坚果」出来就是 5 套同款。
- 同一品牌挤占多套：降 `brand_max_sets`，或在 `exclude` 里排除该品牌的低价款。
- 春节限定生效后某槽位候选锐减：先看「规则与校验」第四段的首选可用款数，再决定是放宽价格区间
  还是显式 `--seasonal-mode score`（只加分），**不要**直接关掉规则。
- 通用套整套只有 3–4 件：场景覆盖撑不住，改用单场景多方案。
- **某场景方案数骤减 / 一套都出不来，且日志出现「场景簇」**：这是 2026-11-24 的最高优先级规则在起作用，
  不是 bug。先看该场景 `clusters` 有没有写对（年货待客写 `["snack"]`、厨房刚需写 `["staple","fresh"]`），
  再看被清空的槽位是不是本来就不属于这个场景。**不要**为了让方案变多写 `clusters: ["*"]`
  或 `--no-scene-cluster`——那是关规则，不是调参。
- **方案数突然变少**：先看开头两行剔除统计（单件倍率 / 品牌白名单）。这是 2026-11-22 的硬口径，
  不要为了让方案变多去放宽；确实要放宽只能在 `assets/selection.json` 里调区间或补品牌，并注明是用户要求。
- **某槽位因为「定制款凑不出组合」回退**：正常，说明页会写「回退全量候选」。想少回退就把该槽位
  `count` 调小、预算放宽，或把该品类更便宜的定制款补进价册备注。
- **整套倍率掉到 2.0 以下**：别急着降 `ratio_min`——先让低倍率兜底生效（`low_ratio.soft_floor`），
  它会改按知名品牌优先排序并尽量出 2 套。只有用户明确说「倍率可以再低」才动 `price.ratio_min`，
  且要在回复里说明是用户要求。
- **想让「知名品牌」这层更严**：改 `marks.known_mode` 为 `tier_only`（只认 S/A 评级）或
  `allow_only`（只认白名单）；改完先小样本跑一次看方案数有没有塌。
- **配额填不满**（2026-11-25 起不用再商量）：品名/单品复用兜底已关闭（`name_unique_hard=true`），
  配额不满就少出套数，`meta.selection.reuse.shortfall` 会写明场景/配额/实出；
  只有**品牌跨套上限**还会按轮次 +1…+7 放宽（QC 记 warning）。要更多套请换槽位品类或拆档位。
- **同性质去重把某场景卡成 0 套**（日志 `同性质/同大类重复 N` 显著变大）：说明该场景的槽位里有两三个
  槽其实在要「同一性质」的货（例如两个槽都是糕点/甜口）。正确处理是**换槽位品类**或放宽预算，
  而不是关 `category.unique_nature`（最高优先级，无兜底）；确实要临时关，必须在回复里说明「本次已按用户要求关闭」。
- **某款被判进了奇怪的性质族**（如「咖啡蝴蝶酥」被判咖啡）：`assets/nature.rules.json` 里调
  `families` 顺序或补 `none` 否决词，别改脚本；改完用 `nature_map.py --pool … --name 关键词` 抽查。
- **枚举引擎 `--engine {dfs|cpsat}`（2026-12-13 起，见 SKILL「脚本一览」）**：默认 `dfs` 是日常主力，别乱切。
  `cpsat` 只在「强约束、可行解少（几十到几百）、要证明全局最优/不被截断漏解」时用——实测 100/800 档
  （1/124 解）CP-SAT 出 OPTIMAL 且与 DFS 逐套一致；但**可行解海量（几千以上）时 CP-SAT 反而更慢且漏解**：
  300 档（10342 解）DFS 1.96s 完整枚举，CP-SAT 122s 超时截断（FEASIBLE，只枚举 7074 解），top-2 漏掉更优方案
  （0.7614 vs DFS 0.7858）。判定口诀：先看日志「过门槛 N 个」，N 大（几千上万）就留在 `dfs`；N 小且你要
  「证明没有更优解」才切 `cpsat`。
