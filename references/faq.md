# 常见问题（按需加载）

## 常见问题

| 现象 | 处理 |
|---|---|
| **任务结束了但没文件交付 / 没有文件也不在运行 / 只留下 rules.json** | 固定口径 48「交付兜底铁律」：先看交付目录有没有最终 xlsx、看 `run_pipeline.py` 退出码与 `[中止]` 原文。有文件 → `present_files`；没文件 → 收尾必须讲「未交付 + 停在哪步 + 退出码 + 原因 + 下一步」，禁止静默结束。中间产物（`rules.json`/`sources_snapshot.json`/`pic_dirs.json`/`source_paths.json`）不算交付 |
| 流水线一启动就退出码 3 | 本地快照过期/缺失，先 `sync_snapshot.py --status` 看是哪一册，再按 `references/sources.md` 拉一版（`--auto` / `--from` / `--dl`） |
| `--download` 报「链接返回的是网页」 | 金山文档分享链接不是直链（要登录）。改用 `--from TAG=<导出的xlsx>` 或 `--dl TAG=<签名地址>`，别死磕直连 |
| 每次任务都重下几百 MB | 看 `--cache-dir` 是否每次不同；正常 2 小时内应命中快照（`FRESH`，日志打「2 小时内不重复下载」） |
| 用户在文档里刚改完价，要立刻出方案 | 直接 `--from A="<刚导出的xlsx>"` 落盘（覆盖当前快照），别等 TTL 自然过期 |
| 快照目录占多大？能删吗 | `A` 约 160MB 原件 + 160MB 原图，`B` 看文档大小；`snapshots/` 是唯一数据来源，**删了就要重新下载+重抽图**，别当临时文件清 |
| 想「一键建好快照预热任务」/ 换机器后恢复 | `python scripts/setup_preheat.py`（自检环境 + 活跃判定 + 打印任务规格），加 `--run` 按需预热一次、`--activity` 只看判定、`--mark-active` 打开工心跳、`--json` 给自动化读、`--interval 3` 换周期、`--write-spec` 落 `<cache>/preheat_task.json`。**按需策略（默认 smart）**：工作日默认预热；周末仅当最近 `--active-hours`（默认 12）内有任务活动才预热；连续 `--idle-days`（默认 3）天无活动就休眠；`--no-smart` 退回「工作日每周期都下」。**定时注册那一下由任务工具按规格建一次，脚本不注册**；已在跑的定时任务就是 `setup_preheat.py --run --smart` |
| **换账号 / 把预热任务分享给别人** | 直接把 `references/预热任务_一键建任务_分享版.md` 丢给新会话，让它照文件建。**该文件自包含**：环境自检、任务规格（name/rrule/status）、提示词模板、退出码处置、验收清单全在里面；路径用 `<SKILL_DIR>` / `<CACHE>` 占位、由脚本输出或手工替换。内含一条实测结论：**rrule 不支持按时段过滤**（`BYHOUR` 只能单个整数，逗号列表会被拒），所以「整天每 2 小时」是唯一可行配置，能省的只有 `BYDAY` |
| 枚举卡住/超时 | 降 `candidate_top`（60→30）、收窄 `sum_max`、提高 `ratio_min` |
| 退出码 8 / 「预估未通过」 | 口径 50 闸门在多档/多场景任务里提前判出塌套数或固定套预算冲突（渲染前就挡，没浪费渲染+QC）。按提示改规则再预估；确认要先看一版才加 `--no-estimate-gate`，并在汇报写明本版未做预估 |
| 某槽位候选为 0 | 放宽 `brand_tier`（加 `B`/`""`）、去掉 `max_price`、换 `match` 关键词 |
| 方案不足 3 套 | 降 `ratio_min`；`item_max_reuse=2`；脚本已按 `brand_max_sets+1..+7` 逐级放宽（品牌跨套超限会写进 QC warning） |
| 明细表「产品图片」整列空白 / 满屏 `[warn] 图片索引缺失` | kdocs 导出件不含图片实体（`xl/media` 空、`cellimages` 空），不是脚本问题。跑 `python scripts/fetch_pics.py --work build` 一条命令补齐（流水线已内置，正常不该出现） |
| 换了个工作空间/会话，图片就下不来了 | 2026-11-18 起已改掉：图片缓存跟着快照走（`snapshots/<TAG>/pics_origin`、`pics`），换 build 目录也命中。若还真下不来，检查有没有误加 `--no-cache`、或 `snapshots/` 被删；先 `python scripts/pic_check.py` 看缺什么 |
| 图还是 100–260px 的糊图 | 说明快照是老的「下载为 Excel」空壳件（447KB 那种，没有 `xl/media`）。`python scripts/sync_snapshot.py --auto --force` 走浏览器通道重拉一版转档件即可；若重拉后个别 ID 还缺，那是源册里这条记录就没图，走 `fetch_pics.py` 兜底并在汇报里标明 |
| Excel 打开主文件没图 / 要 Excel 兼容版 | 固定口径 40：默认只出 WPS 主文件（DISPIMG 内嵌图在微软 Excel 通常不显示图）。接收方用微软 Excel 打开看图时，rules 写 `other.excel_compat_copy: true` 重跑，会额外生成「（Excel兼容版）.xlsx」（openpyxl 锚定图、Excel 可显示）；接收方都用 WPS 就不必开，保持默认 false |
| 同一品牌占太多套 | 降 `brand_max_sets`；把该品牌低价款写进 `category.exclude` |
| 表里混进了「库存售罄后下架」的产品 | 不该发生：`build_candidates` 已全局硬过滤（固定口径 14）。若是用户自己汇总的原表，按备注回价册查并换掉；再跑一次 QC 的售罄/下架检查 |
| 明细表看着不像价册（表头少列、字号偏小、图模糊） | 用了旧版渲染脚本。确认 `render_combo.py` 里 `HEADER_ROW=2` / `SZ_BODY=12` / `IMG_BOX` 存在后重跑；QC 的「模板」「字号」「图片清晰度」三项会报出来 |
| 下载原件后报「不是有效 zip」 | 原件是 WPS `.et` 内核（OLE 复合文档，头 `d0cf11e0`），本来就不是 zip。不要用 unzip/zipfile 打开；`fetch_origin.py` / `sync_snapshot.py --origin` 会自动走 `et_images.py` 解 `ETCellImageData` 流。`file` 命令显示 `Composite Document File V2` 就是对的 |
| 「原图只有 26%」这个旧结论还成立吗 | **不成立了**：那是走 `.et` 通道（只解得出 356 张内嵌、1082 张 `r:link` 附件只有 ~120px）。2026-11-18 起走 weboffice 转档件，A 能拿 1437 张、B 1422 张，附件那批也被解析成真图 |
| 转档件里为什么还有几十张 <10KB | 那几十条在源文档里本来就压得很小（实测 A 有 60/1437 张小图） | 如实说，不要用别的图顶替 |
| `--login` 窗口登录后仍报未登录 | 登录 cookie 没落盘（被强杀）或扫的是另一个账号 | 脚本已改成先 `Browser.close` 再兜底 kill；仍失败就关掉那个专用窗口重跑一次，profile 在 `~/.workbuddy/cache/product-combo-generator/chrome-profile` |
| 图片全空 | 先看 `build/pics/_clean_report.json` 是不是把图判成坏图（几乎全白=懒加载占位，重抓即可）；再检查 `images_index.json` 键是否为 `"A|ID_xxx"`、源 xlsx 是否含 `xl/cellimages.xml` |
| 一个槽位全是同品牌（如调味全是海天） | 属数据事实，汇报时说明；必要时把该品牌从 `brand_max_sets` 口径豁免（改脚本 `brand_max_sets` 或接受现状） |
| 方案数比 `max_sets` 少很多 | **先看是不是「同一档位品名唯一」卡住**（最高优先级，无兜底）：日志 `[warn] 场景「X」因「同一档位品名唯一」少出 N 套`、`combos.json` 的 `meta.selection.reuse.shortfall`。这是规则代价，不许放宽；要更多套就换槽位品类、拆档位或扩候选（加 `match` 大类 / 补品牌白名单） |
| 想在一个档位里多塞定制款 | 不用改任何东西：`top_priority.mark_first=true` 已按「定制件数多 → 评分高」挑选、套内权重 0.30。还嫌少就把 `mark_score_weight` 调到 0.5（上限 1.0）；**不要**为了定制去关性质族或品名唯一，同族/同品名的定制款照样不许同套 |
| 定制款和普通款之间怎么取舍 | 先定制件数、再评分；倍率/价格/簇/性质族等硬门槛在挑选之前就已经卡过，所以「看起来倍率低一点但全是定制」的方案会排在前面，这是用户要的口径 |
| 明明有纽仕兰/沃隆却没被选上 | 先看 mode：2026-12-01 起默认 score，首选只加分不锁死，若被别的品牌顶掉是打分结果而非被剔；要看是不是严格模式用 `--seasonal-mode strict` 复现。再看「规则与校验」第四段的品类占比与窗口（11-15~02-28） |
| 方案里没点牛奶，却被硬塞纽仕兰/沃隆 | 旧版把「任意搭配件」这种混合槽也强行收敛到首选品牌。现行逻辑按槽位品类占比判定，未达标不干预；若仍出现，查该槽位 `match` 是否写成大范围无品类条件、或 `seasonal.min_share` 被调得过低 |
| 肉类休食选了周黑鸭锁鲜款 | 常温款缺货时，锁鲜款和其他品牌同属第 2 层，会按倍率被选中，属预期。要更严格就把该 `match` 收窄到品名/备注含「常温」，或在 rules 里排除锁鲜 |
| 上海专题方案里没看到紫燕 / 普通方案里没看到科尔沁、袋鼠先生 | 看 `meta.fixed_brand`：theme 是 shanghai 还是 non_shanghai（判定只看 rules 主题文字，不看价册产品名），再看 items 的 status/reason；要强制关闭用 `--no-brand-sets`。这两套不顶替周黑鸭 F01，三条照常出 |
| 某品类要不要算「出现了」 | 看 `assets/seasonal.chunjie.json` 的 `scope`（category_any 大类 / member_any 品牌品名补入 / not_any 剔误命中）与组内 `min_share`；只改 json，不改脚本 |
| 想这次不套春节规则 | 加 `--no-seasonal`；默认已是 score（优先但可破），要严格「只选首选」才加 `--seasonal-mode strict`。不要改 json 里的窗口来绕 |
| 春节任务里没看到周黑鸭/特诺娜/纽仕兰那三套 | 看 `combos.meta.seasonal.fixed_sets`：`enabled=false` = 任务文字没含「春节/年货」关键词（补场景名或加 `--fixed-sets`）；`status=skipped` 看 `kind`——`slot_empty` 是价册缺货，`budget`/`no_combo` 是跟随的任务档位预算太紧或倍率太高（F01-F03 没有独立 `price` 可改），调本次任务档位预算/按需配品槽后重跑 |
| 固定套里出现了周黑鸭锁鲜款 | 锚点的 `exclude_any` 丢了，或被别的槽位条件绕开；确认 `fixed_sets[].anchor.exclude_any` 还在（锁鲜/冷鲜/冷藏/冷链/冷冻/冰袋），且该套 `slots` 里没有第二个肉休食槽位 |
| 早餐/日常方案里被硬塞了礼盒 | 多半是加了 `--fixed-sets`，或 rules 的场景名/描述里带了「春节」「年货」字样（auto 判定会命中）；去掉参数或改掉那几个字 |
| 想换固定套的品牌或预算 | 只改 `assets/seasonal.chunjie.json` 的 `fixed_sets`（`anchor.match` / `price` / `slots`），**不改脚本**；改完先用 `gen_combo.py` 单跑一次看「固定套 3/3 套已产出」 |
| 某个场景一套都没出 | 看该场景那段日志：`过门槛 0 个` = 候选不够（放宽该场景 `price` 区间或换更宽的 `match`）；`过门槛 N 个` 却出不来 = 同场景内品名/单品去重卡住（可选品名不够，减 `max_sets` 或换品类结构）。**不要**去动 `name_unique_across_sets` |
| 5 个场景出来的方案像同款 | 场景槽位写重了。每个场景至少换 1–2 个品类，或把预算区间拉开（早餐 180–240 / 送礼 225–320） |
| 明细表「场景」列全是「综合」 | 没写 `category.scenarios`，走的是 `category.slots` 单一结构。按 `references/scenarios.md` 补场景块 |
| 档期里方案没体现出周黑鸭/特诺娜/袋鼠先生/纽仕兰 3.6g 牛奶 | 先看 `meta.date_prefer`：`active=false` 看原因——不在档期（12-01~02-28 之外）或被 `--no-date-prefer`/配置关掉；`active=true` 却没选中 = 硬约束/预算/用户点名规则把这些货卡掉了，属「符合需求前提下」的预期行为（软优先不破硬约束）；想看得更明显可调 `assets/date.brand.prefer.json` 的 `weight`（默认 0.12，别超过 0.30 免得压过倍率/定制主权重）。指定纽仕兰只认 3.6g+纯牛奶+250ml 那一款，纽仕兰其他款不算档期优先 |
| 通用套只有 3–4 件、搭配一条都没命中 | 件数太少撑不住跨场景，改同簇 6 件套（休闲簇：坚果+糕点+肉休食+糖巧+茶咖+饮料；刚需簇：米+油+调味+杂粮+菌菇）；搭配未命中就查 `pairing.hot_pairs` 的 a/b 组条件是否和价册大类名对得上 |
| 想改某个场景的预算/件数 | 只改该场景块里的 `price` / `slots[].count`，不要改全局 `price` 把别的场景也带偏 |
| 套用藏书阁条目后某槽位 0 款 | 该品类在当前价册缺货（`validate --pool` 会点名是哪条哪个槽）。按条目 `fallback` 放宽（换 `大类`、加 `品名 含`），仍为 0 就换结构，别用空槽凑件数 |
| 用户要新增一条收藏 | `collection.py add --json 条目.json --pool build/products.jsonl`，写完同步 `references/collection.md` 表格；id 顺排不复用 |
| 档案库检索报目录不存在 / 索引读不到 | 照常新编；汇报写「档案库未命中（检索未完成）」，**不要**说成「库里没有相似方案」。归档由档案库技能单独处理，本技能只读 |
| 复用档案库方案后 QC 不通过 | 多半是旧 SKU/旧价撞上当前价册：按 `similar` 路径读条目 `说明.md` 借结构和口径，重跑 `gen_combo.py`；不许手改表格或跳过 QC |
| 档案库和藏书阁/偏好模式都命中 | 用户本单点名了结构就听用户的（档案库只作参考）；没点名且档案库 `exact` 才优先整套复用，见第 -1 步纪律 5 |
| 藏书阁条目和本单硬要求冲突 | 硬约束优先（品牌唯一/品名唯一/春节限定）。藏书阁只提供结构，不能为跑通条目去关去重开关 |
| 藏书阁条目看着过时 | 别删，置 `status: paused`（`to-rules` 自动跳过），需要时 `--include-paused` 仍可回溯 |
| 这次方案数明显变少 / 某槽位候选只剩几款 | 先看 `gen_combo` 开头两行：`单件倍率门槛 … 剔除 X 件`、`可识别品牌白名单 … 剔除 Y 件`。多半是 1.2~3.0 或白名单把候选砍掉了，**不要为了凑数去放宽**，按需在 `assets/selection.json` 里补品牌/调区间 |
| 一个方案里出现了两件「同性质」的东西（阿胶糕配糕点、两个肉礼盒） | 正常不该发生：`category.unique_nature` 默认开、且是**最高优先级、无兜底**，按【品名】归族判重。若真出现 → ① 看是不是旧 `combos.json` 重渲染（重跑 `gen_combo.py`）；② 看这两件是不是被归到了两个族（如「咖啡糕点」含咖啡味被判咖啡族）→ 在 `assets/nature.rules.json` 调关键词顺序或加 `none` 词；③ QC「⑧ 性质族」会点名是哪几套、哪一族。**不许手改 combos.json 消掉** |
| 米、面、玉米能不能放同一套早餐 | **能**，这是刻意分开的三族（大米 / 面粉挂面 / 杂粮玉米）。一套早餐本来就要米+面+玉米+油+奶+蛋，它们不是「同性质重复」。别为了「更严」把三族合并——合并后早餐/厨房刚需会直接 0 套 |
| 一套里能不能既有食用油又有坚果（米面粮油＋休闲零食） | **不能**，这是 2026-11-24 起的最高优先级规则：米面粮油是「厨房刚需」簇、坚果糕点肉休食饮料是「休闲待客」簇，同套即整套作废。给每个场景写 `clusters`（从 `assets/scene.clusters.json` 的 `scene_map` 抄），槽位只放该场景的品类 |
| 场景没写 `clusters` 会怎样 | 先按场景名/场合/卖点匹配 `scene_map` 关键词；都没命中（如名字叫「综合」）就按 `default_mode=single` 执行——**同一套里只能出现一个簇**，混簇组合全部作废。所以要么写对 `clusters`，要么把场景名写清楚 |
| 某场景这套明明有货，为什么 0 套 / 被跳过 | 看日志 `[warn] 场景「X」在场景簇「…」内无候选，本场景跳过`：说明该场景声明的簇里没有这个槽位的品类（例如「年货待客」里放了「大米」槽）。改法是把槽位换成该场景的品类，或在 `clusters` 里补上确实需要的簇（要披露），**别去关规则** |
| 用户就是要一套「粮油＋零食」的实用礼 | 那是显式跨簇：在该场景写 `"clusters": ["staple","snack"]`（必要时加 `breakfast`），跑完在汇报里点名「本套按用户要求显式跨簇」。藏书阁条目自带 `clusters`，`to-rules` 会自动带出来，别手删。写 `"*"` 是彻底豁免，只在用户明确说「这次不用分场景」时才用 |
| 春节固定套 F02/F03 突然「未出套」 | 先看 `assets/seasonal.chunjie.json` 里这两条的 `clusters` 还在不在（F02 需要 `["staple","snack","breakfast"]`、F03 需要 `["breakfast","snack"]`）。删掉后按场景名自动判定成 `[snack]`，油/大米/牛奶槽位会被清空 → 整套跳过。补回来即可，**不许改锚点品牌** |
| 想让判定更严/更松，或新品类判不进去 | 只改 `assets/nature.rules.json`：`families` 调顺序与关键词（越具体越靠前）、`class_map` 补大类映射。改完 `python scripts/nature_map.py` 不可用时用 `gen_combo.py` 首行的「性质族 N 个｜品名判定 X/Y 件」自查覆盖率，判不出的会退回大类 |
| QC 报「套内同性质产品重复」 | 说明这版 `combos.json` 是旧的或被人手改过。**不要手改 combos.json 去消掉**，改 rules / nature.rules.json 后重跑 `gen_combo.py` → `render_combo.py` → `qc_combo.py` |
| 想用的品牌没进方案（白牌/自有新牌） | 它不在白名单。长期要卖就加进 `assets/selection.json` 的 `allow_recognized`/`allow_house`；只是本次特例写 `other.brand_allow` |
| 品牌等级为什么不是按在售款数排 | 用户 2026-11-27 纠正：款数只反映供货广度，品牌等级按知名度（S/A/B）判。改 `assets/brand_rating.xlsx`（春节）或 `assets/brand_rating_full.xlsx`（全年）的「知名度等级」「判定依据」列；两表中的「款数序位」仅作参考，**不要拿它当等级** |
| 海鲜/菌菇/巧克力这类方案被白名单清空 | 正常，脚本已按「该品类只有白牌」回退全品牌并披露（`brand_relaxed`）。汇报要点名，别去放宽整份白名单 |
| 定制款明明有却没被优先选上 | 看日志槽位行的「已收敛：【定制】【入仓】优先 a/b」：没有这行 = 该槽位标记款不够件数或备注字段没写「定制/入仓」；`回退` 计数非 0 会写在说明页第四段 |
| 上海品牌套没出 | 看 `meta.fixed_always.items[].kind`：`slot_empty` 是价册缺货（上海牌/阿明/邵万生/立丰/山林/大白兔/读酥世家 某类没货），`budget` 是 `assets/fixed.sets.json` 的 200~400 太紧，`config` 是锚点条件写空。都不许换品牌顶替 |
| 上海品牌套里混进了非上海品牌 | 槽位的 `品牌 在 …` 被删了，或被 `prefer_any` 替成了软优先。恢复 `match: ["品牌 在 …"]` 硬锁（QC 会记 warning 点名） |
| 「XX 是不是上海品牌？」 | 先查 `assets/shanghai.brands.json` 的 `brands[].name`/`alias` 与 `excluded`，也可直接看目录【上海品牌】列；**不要**只凭价册目录页的「品上海」或包装上的「上海」字样下结论。两边都没有再联网查「品牌主体 + 注册地」，结论回写 json 与 `selection.json` 的 `brands.shanghai`（两处同步，不改脚本） |
| 「目录里的【上海品牌】【品上海】【进博会品牌】怎么来的 / 怎么改？」 | 三列都是 `brand_tags.py` 按品牌自动算的只读标签；口径与资料源见「主选品目录里的三个品牌标签」一节。改标签只能改三个资料库文件，再跑 `pool_catalog.py upgrade-tags` 或价册刷新；直接改目录表里的三列会在回导时被重算覆盖 |
| 「目录里两个产品条码一样，只留一个」「同条码去重怎么保留的？」 | 固定口径 31：只认纯数字 8~20 位为有效条码；同码组内先留启用款、再按目录优先级（固定口径 30）取最靠前一条；「自组无条码/无条码/待更新/组合无条码/多值条码」等占位文本不参与去重、全部保留。保留/移除明细在目录 JSON 的 `barcode_dedup.removed_items`，刷新报告 `barcode_dedup` 带前 20 条 |
| 「全部产品都要上海品牌」 | 白名单取 `brands.shanghai`（21 个）、槽位逐槽 `品牌 = X` 硬锁、关掉常驻固定套（`--no-always-sets --no-fixed-sets`）。交付后逐件复核 100% 命中，说明页写明「N 件全部在上海品牌内」。倍率会天然偏低（上海本地企业不虚标市场价），不要为凑倍率混外地品牌 |
| QC 报「同一档位品名重复」/「单品复用超限」 | **2026-11-25 起这是判失败项，不是 warning**：品名唯一已升为最高优先级、复用兜底关闭。改法只有换槽位品类或拆档位重跑；`combos.json` 里 `reuse.relax_level>0` 多为旧版产物，直接重跑 `gen_combo.py`，不许手改 |
| 说明页还是旧的四段结构 | 用了旧版 `render_combo.py`（没有「四、选品口径」段）。确认脚本已是 1.2.0 版后重跑，不要手改 xlsx |
| 有商品因为「链接是空的 / 待更新」被剔掉 | 不该发生：礼品渠道不看链接（`links.require=false`）。查 rules 里有没有人写了 `other.require_link: true`，或 `match` 里夹了 `链接 含 http` 这类条件；去掉后重跑 |
| 汇报里被要求「核一下京东有没有货」 | 直接说明我们是礼品渠道、不做公域平台，选品不核有货（`verify_public_platform_stock=false`）。用户仍坚持才当次破例，并写明「按链接/有货要求筛过，非常规口径」 |
| 三层优先里「知名品牌」这层一次都没生效 | 正常：白名单已在候选阶段硬过滤，剩下的本来就都是知名品牌，所以只有「该品类只有白牌、槽位被放宽」时才会出现第 3 层。想让这层更严就改 `marks.known_mode: "tier_only"`（只认 S/A 评级） |
| 某场景整套倍率只有 1.7~1.9，方案还是出不出来 / 只出一套 | 看日志「低倍率兜底」行：触发后会按知名品牌优先排序并尽量给 2 套；只出 1 套说明候选里没有品名不冲突的第二套（脚本不为凑数放宽复用）。要更多套就放宽该场景预算或换槽位品类，**别降 `ratio_min` 或改 `item_ratio`** |
| 想调低倍率兜底的软门槛 | 只改 `assets/selection.json` 的 `low_ratio.soft_floor`（默认 2.0）与 `alt_sets`（默认 2），或本次在 rules 里写 `low_ratio`；不要改脚本，也不要用它替代 `price.ratio_min` |
| 某槽位 any 条件报「疑似死条件/全池 0 款命中」 | 字段名或取值对不上价册：品类用「含/在」别用「=」，肉制品别只写「肉及肉制品」一种大类，真实取值见 references/schema.md 的 28 类清单；改条件写法重跑，别去关品名/性质族/场景簇硬约束 |
| 交付表里出现一堆「/」，但价册原表明明有值 | **假空**（固定口径 37）。先跑 `python scripts/qc_fake_slash.py --pool <products.jsonl> --xlsx <交付表>` 定位是「记录缺字段」还是「渲染丢值」。绝大多数是**记录装配丢字段**：从条码恢复/目录补捞/手工构造来的记录只带部分字段就塞进了渲染池。修法是按 `_src`/`_sheet`/`_row` 回 `products.jsonl` 取全字段后重跑生成，**不许在 xlsx 里手填**。注意 QC 的逐格核对是拿同一份记录当基准（自证），它过了不代表这里没问题 |
| `qc_fake_slash.py` 报「无源」很多行 | 表的品名与池里对不上：可能用了旧池（`products_active.jsonl` 与当前快照不同批），或品名被手工改过。换当前 `products.jsonl` 重跑；仍对不上就是交付表的品名被动过，按 L0-6 重跑生成 |
| 固定套全跑到一个独立「固定套」sheet，没并进 300/500 档 | 固定口径 38：`fixed_sets_price_follow=false` 现在**只**让预算回退写死价，不再决定工作表；并入由 `other.fixed_sets_merge_tier`（默认 true）控制。若仍是独立档，检查是否被写成了 `false`，或看 `other.fixed_sets_sheet_map` 是否要把 S01→500、B02/B03/F01/F02/F03→300 显式钉住；说明页只说「并入工作表」不是说「预算跟随」 |
| 品类槽位条件写死导致某档一套都出不来 | 固定口径 39：先在 rules 上跑 `python scripts/slot_cond.py --check <rules.json>`，看 `=` 是否被降级为 `含`、别名表 `assets/slot_alias.json` 是否覆盖该取值；自动纠正后仍真死，`dead_slot_guard=abort` 会直接中止（退出码 6），按报错改条件写法，不要关品名/性质族/场景簇硬约束；只是想先出套可临时 `--dead-slot-guard warn` |
| 「价册新增的 SKU 怎么进目录/怎么摘出来」 | 固定口径 42：刷新会话目录（`pool_catalog.py refresh`）时真正新 SKU（`bridge_kind=='new'`）走自动轻量分类、`review_status='自动通过'`、进目录 records，可被单品摘取；倍率不达标 status=review（不进组合）但仍可摘。要写回成内置新基线须显式加 `--update-baseline`（留 `.bak_刷新回写_时间戳`、打印 sku_key 差集、JSON+xlsx 同步）；单品摘取脚本 `build_single_pick.py` 已内置该 refresh 前置（默认只刷会话目录，写回基准须显式 `--update-baseline`），并在渲染前跑干跑闸门（口径 50 单品版，退出码 8 中止）。售罄 L0-4、身份歧义照旧独立判定，不放宽 |
| 「金额怎么是原始浮点一长串 / 要按金山显示的数字」 | 固定口径 41：价格四列（集采/代发/京顺/市场）已按各格 number_format 用 Decimal+ROUND_HALF_UP 取金山显示值（98.5714→99、16.335→16.34、21.945→21.95），仅这四列、其余数值列不动；products 带 `_raw_<字段>`/`_fmt_<字段>` 供 QC 反算防手改。上一单 `apply_display.py`/`products_raw.jsonl` 是临时方案、已废弃。金山在线整体错行段（如 P1686 八珍沙琪玛 21.78）采信行内身份正确的快照值，不采信错行值 |
| 「米面粮油实用装全被剔 / 礼盒装和实用装怎么都要 / 装型怎么配」 | 固定口径 47：任一槽位写 `pack_type: gift\|practical` 即进装型模式（全局 `gift_only` 让位给槽级过滤）。同一 `tier` 下写礼盒场景 + 实用场景两组，render 按 tier 并进同一张表。实用装靠 `assets/selection.json` 的 `practical.words` 品名词表识别、礼盒优先；某类凑不出就少出套、不放宽。核对命令行「装型模式：候选池礼盒 X/实用 Y/其他 Z」与 QC「装型 pack_type」项。示例见 `assets/rules.sample.json` 示例9 |
