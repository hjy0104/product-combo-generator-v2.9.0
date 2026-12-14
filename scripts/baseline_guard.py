# -*- coding: utf-8 -*-
"""基准目录写入保护：任何落到 assets/catalog/pool_catalog.json 的写入，先留时间戳备份

背景（2026-12-11）：17:55 有一次基准目录被改写、且**没留任何 .bak**——查下来是
「全量开放」改造顺手重写了基准；`--update-baseline` 那条路本来就有备份
（`.bak_刷新回写_时间戳`），漏的是**绕过该开关、直接把基准路径当 --out 写**的路径
（`pool_catalog.py refresh --out assets/catalog/pool_catalog.json`、`catalog_install.py`）。

这个模块给「写基准」这件事补一道兜底：不管从哪条路写，只要目标是基准目录且文件已存在，
就先把旧文件复制成 `pool_catalog.json.bak_<tag>_<时间戳>`，再放行写入。
备份失败即视为写入失败（宁可不写，也不要无声覆盖掉人工维护的启用/停用、分类、优先级）。

用法：
    from baseline_guard import backup_if_baseline
    backup_if_baseline(out_path, tag='导出覆盖')
"""
import shutil
from datetime import datetime
from pathlib import Path

SKILL = Path(__file__).resolve().parent.parent
BASELINE = (SKILL / 'assets' / 'catalog' / 'pool_catalog.json').resolve()


def is_baseline(path):
    """判断目标路径是否就是内置基准目录（解析软链/相对路径后再比）"""
    try:
        return Path(path).expanduser().resolve() == BASELINE
    except Exception:
        return False


def backup_if_baseline(path, tag='写回'):
    """目标是基准目录且已存在 → 先复制一份带时间戳的 .bak，返回备份路径；否则返回 None

    - 备份名：pool_catalog.json.bak_<tag>_<YYYYmmdd_HHMMSS>（同秒重复写入会复用同名备份，不堆副本）
    - 备份失败会抛异常，由调用方中止写入（不允许无声覆盖）
    """
    if not is_baseline(path):
        return None
    src = BASELINE
    if not src.exists():
        return None
    ts = datetime.now().strftime('%Y%m%d_%H%M%S')
    bak = src.with_name(f'{src.name}.bak_{tag}_{ts}')
    if bak.exists():
        return bak
    shutil.copy2(src, bak)
    print(f'[基准备份] {src.name} → {bak.name}')
    return bak


if __name__ == '__main__':
    import sys
    target = sys.argv[1] if len(sys.argv) > 1 else str(BASELINE)
    print(f'基准目录：{BASELINE}')
    print(f'目标路径：{Path(target).expanduser().resolve()}')
    print(f'是否基准：{is_baseline(target)}')
