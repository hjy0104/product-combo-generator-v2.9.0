# 版本信息 · VERSION

| 项目 | 值 |
| --- | --- |
| 技能名称 | product-combo-generator（产品组合生成器） |
| 技能版本 | **2.9.0** |
| 版本来源 | `SKILL.md` frontmatter `version: 2.9.0` |
| 打包时间 | **2026-12-16 13:40（GMT+8）** |
| 打包人 | hjy0104 |
| 来源目录 | `C://Users//17539//.workbuddy//skills//product-combo-generator` |
| 发布标签 | `v2.9.0` |
| 仓库 | `hjy0104/product-combo-generator-v2.9.0`（私有） |
| 文件数 | 113（技能本体 109 + 说明/元数据 4） |
| 包体积 | 34.35 MB（技能本体） |
| SKILL.md SHA256 | `9bdb31425dff8a9187b85b5ce383088e041433fd1859aaf141522263807524ae` |
| SKILL.md 行数 | 2479 行（约 348 KB） |
| 本次更新 | 2026-12-16 增量同步（相对 12-15 首次打包） |

## 打包口径

- 保留：`SKILL.md`、`_user_meta.json`、`assets/`、`scripts/`、`references/` 全部有效文件。
- 排除：根目录 `build/`（运行产物，跑一次流水线即重新生成）、`__pycache__/`、`*.pyc`、以及 `*.bak*` 历史备份（含本次新增的 `SKILL.md.bak_*`、`*.bak-vN`）。
- 校验：`MANIFEST.sha256` 对 109 个文件逐一记录 SHA256（清单自身除外），可用 `sha256sum -c MANIFEST.sha256` 复核。

## 本次（12-16）相对 12-15 快照的变化

- **SKILL.md 瘦身重写**：2540 行 → 2479 行；SHA256 `7fd73417…` → `9bdb31425dff8a9187b85b5ce383088e041433fd1859aaf141522263807524ae`，规则结构重整。
- **14 个文件更新**：`SKILL.md`、`assets/` 下 fixed.sets / nature.rules / scene.clusters / selection，`references/rules.md`，以及 `scripts/` 下 gen_combo / render_combo / qc_combo / run_pipeline / selfcheck / fallback_relax / proptest_invariants。
- **新增**：`assets/golden/`（golden 测试用例 7 件）、`assets/proportion.templates.json`、`scripts/golden_guard.py`、`references/` 下 SKILL-full / faq / proportions / skill-background 4 篇。
- **版本不变**：仍为 2.9.0，属于同版本内的规则与脚本修订；标签 `v2.9.0` 指向本次最新提交。
