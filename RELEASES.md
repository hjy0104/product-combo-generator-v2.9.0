# 版本记录 · RELEASES

> 每次打包上传一个版本，一版一个仓库（`product-combo-generator-v<版本>`），最新在最上。

## v2.9.0（增量同步）— 2026-12-16 13:40（GMT+8）

- **类型**：同版本内容修订（版本号不变，规则与脚本更新）
- **仓库**：`hjy0104/product-combo-generator-v2.9.0`（私有）｜标签 `v2.9.0`（指向本次最新提交）
- **文件数 / 体积**：113 个文件（技能本体 109 + 说明/元数据 4）/ 技能本体 34.35 MB
- **SKILL.md**：2479 行 / 356,377 字节，SHA256 `9bdb31425dff8a9187b85b5ce383088e041433fd1859aaf141522263807524ae`（12-15 版为 2540 行 / `7fd73417…`）
- **更新文件 14 个**：`SKILL.md`、`assets/fixed.sets.brand.json`、`assets/fixed.sets.json`、`assets/nature.rules.json`、`assets/scene.clusters.json`、`assets/selection.json`、`references/rules.md`、`scripts/fallback_relax.py`、`scripts/gen_combo.py`、`scripts/proptest_invariants.py`、`scripts/qc_combo.py`、`scripts/render_combo.py`、`scripts/run_pipeline.py`、`scripts/selfcheck.py`
- **新增文件 13 个**：`assets/golden/` 下 7 件、`assets/proportion.templates.json`、`references/` 下 SKILL-full.md / faq.md / proportions.md / skill-background.md、`scripts/golden_guard.py`
- **排除**：`build/`、`__pycache__/`、`*.pyc`、`*.bak*`（含 `SKILL.md.bak_*` 与 `assets/*.bak-vN`）

## v2.9.0 — 2026-12-15 00:15（GMT+8）

- **类型**：版本归档上传
- **仓库**：`hjy0104/product-combo-generator-v2.9.0`（私有）｜标签 `v2.9.0`
- **文件数 / 体积**：101 个文件 / 26.33 MB（技能本体 96 + 说明与元数据 5）
- **SKILL.md**：2540 行 / 368.8 KB，SHA256 `7fd73417aca677f12a4a80399572a649090fb1bd7ca585e3dfc2a2b0dec93754`
- **新增口径**：固定口径 53–66（目录特化软优先、自检自愈、品牌索引、礼盒分层、价格倒挂硬排除、固定套件数实测、L7 四档收敛、30 场景标签、主品智能选、全品牌唯一增强、槽位角色推断、主品独占、单位成本与粮油结构）
- **新增脚本**：`selfcheck.py`、`render_combo.py`、`qc_combo.py`、`run_pipeline.py`、`refresh_sources.py`、`sync_snapshot.py`、`fetch_pics.py`、`et_images.py`、`pic_check.py`、`fine_scene.py`、`proptest_invariants.py`、`ppt_single.py`、`setup_preheat.py`
- **排除**：根 `build/`（约 12 MB 运行产物）、`scripts/build/`、`__pycache__`、`*.pyc`

## v2.7.2 — 2026-12-14（历史，已单独成库）

- 仓库：`hjy0104/product-combo-generator-v2.7.2`（私有）
- 说明：同一打包口径的上一版归档，内容为本机技能目录当时的快照。

## v2.6.4 — 2026-12-12 22:34（GMT+8）（历史，已单独成库）

- 仓库：`hjy0104/product-combo-generator-v2.6.4`（私有）｜标签 `v2.6.4`｜提交 `2cf2e289`
- 文件数 / 体积：102 个文件 / 24.86 MB（含首次建立 README、VERSION、RELEASES、MANIFEST、.gitignore）
- SKILL.md：2340 行 / 356,763 字节，SHA256 `00f7c17031d0dac483953f834cd8617160f817bb379230e0f07f993c2c948df1`
- 口径范围：固定口径 0–52
- 排除：22 份 `SKILL.md.bak_*` 等历史备份、`__pycache__`、`build*/` 下约 2.3 GB 方案产物
