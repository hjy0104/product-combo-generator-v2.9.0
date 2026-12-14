# 版本信息 · VERSION

| 项目 | 值 |
| --- | --- |
| 技能名称 | product-combo-generator（产品组合生成器） |
| 技能版本 | **2.9.0** |
| 版本来源 | `SKILL.md` frontmatter `version: 2.9.0` |
| 打包时间 | **2026-12-15 00:15（GMT+8）** |
| 打包人 | hjy0104 |
| 来源目录 | `C:\Users\17539\.workbuddy\skills\product-combo-generator` |
| 发布标签 | `v2.9.0` |
| 仓库 | `hjy0104/product-combo-generator-v2.9.0`（私有） |
| 文件数 | 101（技能本体 96 + 说明/元数据 5） |
| 包体积 | 26.33 MB |
| SKILL.md SHA256 | `7fd73417aca677f12a4a80399572a649090fb1bd7ca585e3dfc2a2b0dec93754` |
| SKILL.md 行数 | 2540 行（约 369 KB） |

## 打包口径

- 保留：`SKILL.md`、`_user_meta.json`、`assets/`、`scripts/`、`references/` 全部有效文件。
- 排除：根目录 `build/`（约 12 MB 运行产物：products.jsonl / combos.json / images_index.json / catalog_*.json 等，跑一次流水线即重新生成）、`scripts/build/`（快照路径缓存）、`__pycache__/`、`*.pyc`、以及任何 `*.bak_*` 历史备份（本次源目录已无备份文件）。
- 校验：`MANIFEST.sha256` 对 100 个文件逐一记录 SHA256（清单自身除外），可用 `sha256sum -c MANIFEST.sha256` 复核。

## 内容构成

| 组成 | 说明 |
| --- | --- |
| `SKILL.md` | 技能主文档：三条最高硬约束、固定口径 0–66、交付模板与质检规则（2540 行） |
| `assets/` | 价册目录快照 `pool_catalog.json`（32 项资产）、返回模板 xlsx、甜卿 PPT 模板、场景簇/性质族/档位策略/品牌索引等判定表 |
| `scripts/` | 39 个 Python 脚本 + 4 个 JS（`gen_combo.py` 枚举、`render_combo.py` 渲染、`qc_combo.py` 质检、`run_pipeline.py` 流水线、`selfcheck.py` 自检自愈、`pool_catalog.py` 目录对齐、PPT 与单品清单等） |
| `references/` | 8 篇参考文档（含 `预热任务_一键建任务_分享版.md`） |

## 相对 v2.7.2 的主要变化

- **固定口径 53–66**（2026-12-12 → 2026-12-14）：目录特化三项软优先、`selfcheck.py` 自检自愈闭环、品类品牌索引、礼盒按套分层、价格倒挂商品全局硬排除、固定套件数实测驱动、L7 槽位四档收敛放宽、主目录 30 场景细粒度标签、主品智能选与三层角色、全品牌唯一增强、全局槽位角色推断、主品单品/品名全局独占、单位成本 + 粮油结构约束。
- **脚本扩充**：新增 `selfcheck.py`、`render_combo.py`、`qc_combo.py`、`run_pipeline.py`、`refresh_sources.py`、`sync_snapshot.py`、`fetch_pics.py`、`et_images.py`、`pic_check.py`、`fine_scene.py`、`proptest_invariants.py`、`ppt_single.py`、`setup_preheat.py` 等。
- **文档扩充**：`references/` 新增预热任务一键建任务分享版。
