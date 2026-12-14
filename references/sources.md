# 数据源：本地快照（每 2 小时一版，覆盖旧文件）

价册（A 2027春节特刊 / B 2026全年品价册）放在金山文档里，是在线文档、实时更新。
2026-11-18 起**不再每次任务现拉现扒**，改为本地快照镜像：

- 拉一版就落成本地 `xlsx`，存在 `~/.workbuddy/cache/product-combo-generator/snapshots/<TAG>/`；
- 超过 2 小时再拉时**就地覆盖**同名文件（不按日期堆副本）；
- 任务期间提取、枚举、渲染**只读本地文件**，全程不联网；
- 图片也进快照（原件抽出的真原图 + 在线导图缓存），换工作目录、换会话都不重新扒。

为什么这么改：每次任务都现拉现扒，会遇到三件事——① 分享链接要登录，直连经常拿不到；
② 老的「下载为 Excel」通道不含图片字节，图片得回在线文档逐格导，登录态失效/懒加载/超时会「扒不下来」；
③ 在线导图被 WPS 限在 300%（有效 100–260px），图永远糊。
快照把这些一次性代价摊到每 2 小时一次，任务里就是读本地。

**关键突破（2026-11-18 实测）：换一条导出通道，图片问题一起解决。**
浏览器里点「导出为 Excel」走的不是那个 447KB 的旧导出，而是 weboffice 的异步转档接口：

```
POST /api/v3/office/file/<fid>/async-export   {format:'xlsx', store_type:'temp', clientID:<conn_id>}
  → {task_id, task_type:"normal_export"}
GET  /api/v3/office/asynctasks/normal_export?id=<task_id>
  → status=finished 后 data.url 是签名地址（weboffice ks3 /tmp/exportfiles/…，约 1 小时有效）
```

转档件**自带 `xl/media/*` 真图和 `xl/cellimages.xml` 映射**，不再是空壳：

| 册 | 原生格式 | 导出件大小 | 表数 | 图片 | 耗时 |
|---|---|---|---|---|---|
| A 2027春节特刊 | WPS `.et` | 528 MB | 108 | **1437 张**（中位 136KB） | 生成 76s + 下载 ~1min |
| B 2026全年品价册 | `.xlsx` | 1122 MB | 64 | **1422 张** | 生成 129s + 下载 ~1.5min |

对比老通道：A 用 159MB 的 `.et` 只能解出 356 张内嵌图，剩下 1082 张是 `r:link` 附件、源里只有 ~120px；
转档件把这 1082 张也解析成真图了。所以**数据和图片一次到手，不用再单独取原件、也不用在线导图**。
`scripts/kdocs_pull.js` 就是这套接口的实现，`sync_snapshot.py --auto` 会自动用它（直连失败即降级）。

## 一、目录结构

```
~/.workbuddy/cache/product-combo-generator/
├── snapshots/
│   ├── A/                              2027春节特刊
│   │   ├── current.xlsx                ★ 数据快照（唯一事实来源，每次刷新覆盖）553MB/108 表
│   │   ├── prev.xlsx                   上一版（仅 --keep-prev 时存在）
│   │   ├── meta.json                  拉取时间 / sha1 / 大小 / 来源 / 最近 12 次历史
│   │   ├── origin/                    原件本体（可选，WPS .et，老的取原件通道才用）
│   │   ├── pics_origin/               ★ 从 current.xlsx 的 xl/media 抽出的真图（实测 1496 张 / 1.2GB）
│   │   └── pics/                      在线导图缓存（只在源册没有 media 时兜底）
│   └── B/ …                            全年品价册：current.xlsx 1177MB/64 表，pics_origin 1550 张
├── state.json                          全局登记（兼容旧脚本：path/fetched_at/sha1/origin）
└── chrome-profile/                     浏览器通道专用登录态（扫码一次长期有效）
```

> 磁盘占用参考：A+B 合计约 5GB（两册 current.xlsx ~1.7GB + 抽出的原图 ~2.4GB）。
> 吃紧时优先删 `origin/` 里的 `.et`（已经不需要了），`pics_origin/` 和 `current.xlsx` 别删。

`meta.json` 关键字段：

```json
{
  "tag": "A", "name": "甜卿品牌管理-2027春节特刊",
  "fetched_at": "2026-11-18T14:48:44+08:00",
  "method": "kdocs-browser | from-file | download_file | direct-download | migrate-legacy",
  "size": 474025, "sha1": "661eb904…", "times_fetched": 5,
  "origin": {"path": "…/origin/A-2027春节特刊-原件.et", "media": 356, "ext_refs": 1082,
             "pics_dir": "…/pics_origin", "fetched_at": "2026-11-18T14:46:19+08:00"},
  "history": [{"at": "…", "sha1": "…", "size": 474025, "method": "from-file"}]
}
```

## 二、保鲜规则

| 项 | 值 |
|---|---|
| 默认保鲜阈值 TTL | **2 小时**（`assets/sources.config.json` 的 `ttl_hours`，`--ttl` 可临时覆盖） |
| 判定依据 | `meta.json` 的 `fetched_at`；没有时退回 `current.xlsx` 的 `mtime` |
| 超期后果 | **禁止出方案**：`run_pipeline.py` 直接退出码 3，不进入提取 |
| 例外 | 用户明确同意用旧数据加 `--allow-stale`，交付表会印「每 2 小时覆盖一版 + 距今最旧 X 小时」 |
| 覆盖粒度 | 每个源只留一版；`--keep-prev` 才多留一个 `prev.xlsx` |

同一 2 小时内做第二个任务，`--auto` 会打印「2 小时内不重复下载」并直接返回，不会重复拉几百 MB。

## 三、刷新路径（按推荐顺序）

### ⓪ 浏览器通道（主力，全自动，一条命令）

```bash
python scripts/sync_snapshot.py --auto --work build            # 按 TTL 判断，需要就拉
python scripts/sync_snapshot.py --auto --work build --force    # 无视 TTL，强制拉一版
python scripts/sync_snapshot.py --auto --work build --login    # 首次：开窗口扫码（专用 profile）
```

`--auto` 内部顺序：① 直连下载（公开直链才成功）→ ② **浏览器通道**（`kdocs_pull.js`）→
③ 都失败则退出码 3 并打印手工兜底命令。`--no-direct` / `--no-browser` 可分别关掉。

`kdocs_pull.js` 单独用也行（调试/只取一份文件时）：

```bash
node scripts/kdocs_pull.js --share "https://www.kdocs.cn/l/xxx" --out build/A.xlsx --mode xlsx
node scripts/kdocs_pull.js --share "..." --out build/A.et                        # 原生格式（A 是 .et）
node scripts/kdocs_pull.js --share "..." --out ... --login                       # 首次扫码
node scripts/kdocs_pull.js --share "..." --out ... --timeout 1200                # 大表超时放宽
```

退出码：`0` 成功 / `2` 参数或 Chrome 起不来 / `3` 未登录 / `4` 导出或下载超时 / `5` 拿到的不是表格。

**登录态**存在 `~/.workbuddy/cache/product-combo-generator/chrome-profile`（**专用** profile，
不碰用户自己的 Chrome、也不影响用户正在用的窗口）。扫码一次之后无头运行免登录；
判断是否还有效就看退出码，3 就是过期了，重跑一次 `--login`。
关闭必须走 CDP `Browser.close` 再兜底 kill，否则刚扫的 cookie 可能没落盘（脚本已处理）。

### ① 导出的 xlsx（手上已经有文件）

```bash
python scripts/sync_snapshot.py --from A="D:/下载/春节特刊.xlsx" --work build
```

`--from` 的文件若自带图片实体（`xl/media` + `xl/cellimages.xml`，浏览器通道的转档件就是），
脚本会自动把 `xl/media/*` 抽成 `pics_origin/ID_xxx.*`；如果是老的「下载为 Excel」空壳件，
只换数据、图片继续用缓存。

### ② 原件本机 / 签名地址（想拿原始二进制时）

```bash
python scripts/sync_snapshot.py --origin A="D:/下载/春节特刊.et" --work build
python scripts/sync_snapshot.py --dl     A="https://ksc-bj.ag.wps.cn/api/object/2_xxx" --work build [--login]
```

`.et`（OLE 复合文档，头 `d0cf11e0`）和带图 xlsx 都认；只换图，不动 `current.xlsx`。
一般不需要：转档件本身已带图（实测 A 1437 张 vs 官方 `.et` 只有 356 张内嵌）。

### ③ 直连下载（只在公开可下载时可用）

`--auto` 的第一步。金山文档分享链接基本都返回登录页，脚本会明确报「链接返回的是网页」，
然后自动降级到浏览器通道，不用人工干预。

拿不到时的兜底：让用户「打开文档 → 右上「…」→ 下载为 Excel(.xlsx)」，再 `--from`。
**一次直连 + 一次浏览器通道即可，不要连试十几遍。**

## 四、覆盖语义（这是用户明确要的）

- 每次刷新把新文件**覆盖**到 `current.xlsx`，旧版不保留（`--keep-prev` 才留一版 `prev.xlsx`）。
- `meta.json` 的 `history` 保留最近 12 次（时间 / sha1 / 大小 / 来源），用来回答「线上有没有改」：
  新文件 sha1 与上次相同会打印「线上这段时间没改」。
- `pics_origin/`、`pics/`、`origin/` **不会被刷新清空**：换掉的是数据文件，图片按 ID 增量复用。
  个别商品下架后其旧图留在目录里无害，渲染只按本单 ID 取。
- 首次运行会把旧的平铺缓存（`A-2027春节特刊.xlsx`、`A-2027春节特刊-原件.et`）**自动迁移**进
  `snapshots/A/`，不会触发重新下载。

## 五、常用命令

```bash
# 看状态：0=全部新鲜，3=有源需要刷新
python scripts/sync_snapshot.py --status
python scripts/sync_snapshot.py --status --tags A

# 按 TTL 自动刷新（需要时下载并覆盖）
python scripts/sync_snapshot.py --auto --work build
python scripts/sync_snapshot.py --auto --work build --force        # 无视 TTL 强制刷一版

# 手上已有文件/地址
python scripts/sync_snapshot.py --from   A="<xlsx>"  --work build
python scripts/sync_snapshot.py --origin A="<.et>"   --work build
python scripts/sync_snapshot.py --dl     A="<url>"   --work build [--login]

# 只写路径文件（流水线消费），不下载
python scripts/sync_snapshot.py --paths --work build
```

`--auto` / `--paths` 会写三个文件到 `<work>`：

| 文件 | 内容 | 谁用 |
|---|---|---|
| `source_paths.json` | `{tag: current.xlsx 路径}` | `extract_pool.py`（经 run_pipeline） |
| `pic_dirs.json` | 每册的 `pics_origin` / `pics` 目录 + 张数 | `fetch_pics.py`、`render_combo.py --pics`、`run_pipeline.py` |
| `sources_snapshot.json` | 快照时间 / 年龄 / sha1 / 图片张数，`mode: "mirror"` | `render_combo.py` 写进交付表「规则与校验」 |

## 六、边界（不要越线）

- **不许**拿过期快照出方案，也不许调大 TTL、手改 `meta.json` 的 `fetched_at` 假装刚刷新。
- **不许**把快照目录当临时文件清理。`pics_origin` 是花几分钟 + 几百 MB 原件抽出来的；
  删了就得重新下原件，且很多图再也拿不到更清的版本。
- **不许**按日期堆版本（`current-1118.xlsx`、`current-1119.xlsx` 这种）——一个源只留一版。
- **不要**为了省事把下载的文件改名塞进别处冒充刷新；登记时间失真，下次判断就没了依据。
- 汇报里要写清「本地快照拉取时间 + 距今多久」，别让用户以为是刚刷的。

## 七、排障

| 现象 | 原因 / 处理 |
|---|---|
| `--auto` 报「链接返回的是网页」 | 正常现象（分享链接不是直链），会自动降级到浏览器通道；若连浏览器通道也失败才需要手工 `--from` |
| 浏览器通道退出码 3 | 专用 profile 的金山文档登录态过期：`--login` 开窗口扫码一次 |
| 浏览器通道退出码 4 | 服务器生成导出件超时（大表 1–3 分钟，网络差时更久）：`--timeout 1200` 重试 |
| 浏览器通道退出码 2 | Chrome 没起来：多半是专用 profile 被没退干净的窗口占着，关掉那个窗口 |
| 状态一直 `MISSING` | 该册从没拉过：`--auto --tags B --login` 拉一版；或 `--tags` 拼错 |
| 刚刷新又显示过期 | 机器时间/时区异常，或有两个 `--cache-dir`；`--status` 看实际路径 |
| 图片还是 100–260px | 用的是老空壳导出件（447KB 那种）。重新 `--auto --force` 走浏览器通道，转档件自带真图 |
| `--dl` 报未登录（rc=3） | 加 `--login` 开窗口扫码一次；登录态在专用 profile，之后免登录 |
| `--login` 登录后仍报未登录 | cookie 没落盘（被强杀）或扫的是另一个账号；关掉专用窗口重跑一次 |
| 下载原件后报「不是有效 zip」 | `.et` 是 OLE 复合文档，本来就不是 zip；脚本自动走 `et_images.py`，别用 unzip 打开 |
| 换台机器/换工作空间图就没了 | 快照在 `~/.workbuddy/cache/…`，跟着用户走；换机器要重新拉一版（含扫码一次） |
| 磁盘吃紧 | A+B 约 5GB。可删 `origin/` 里的 `.et`（不再需要），`pics_origin/` 与 `current.xlsx` 别删 |
