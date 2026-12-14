# -*- coding: utf-8 -*-
"""图片能力自检：一条命令回答「我这个任务空间能不能嵌图、还缺多少、下一步跑什么」

用法：
    python scripts/pic_check.py [--pool build/products.jsonl] [--pics build/pics] [--clean build/pics_clean]

检查项：
    1. 四件套脚本是否齐全（plan_cellpics.py / grab_cellpics.js / cdp.js / clean_cellpics.py）
    2. 本机 Chrome 是否存在（通道 A 的前提）
    3. 产品池里有多少个 DISPIMG ID、其中多少已经在本地有图
    4. 源册是否自带图片实体（有 = 通道 B 够用）
    5. 给出下一步该执行的具体命令

退出码：0 = 齐了可以直接渲染；1 = 还缺东西
"""
import argparse
import json
import os
import sys
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
except Exception:
    pass

HERE = Path(__file__).resolve().parent
SKILL = HERE.parent
NEED = ['fetch_pics.py', 'plan_cellpics.py', 'grab_cellpics.js', 'cdp.js', 'clean_cellpics.py']
CHROME = [r'C:\Program Files\Google\Chrome\Application\chrome.exe',
          r'C:\Program Files (x86)\Google\Chrome\Application\chrome.exe',
          os.path.expandvars(r'%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe')]


def ok(b):
    return '✓' if b else '✗'


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--pool', default='build/products.jsonl')
    ap.add_argument('--pics', default='build/pics')
    ap.add_argument('--clean', default='build/pics_clean')
    a = ap.parse_args()

    bad = 0
    print('=' * 62)
    print('图片能力自检')
    print('=' * 62)

    # 1) 脚本
    print('\n[1] 脚本齐全度')
    for n in NEED:
        p = HERE / n
        print(f'  {ok(p.exists())} {n}  {p}')
        if not p.exists():
            bad += 1

    # 2) Chrome
    ch = next((c for c in CHROME if os.path.exists(c)), None)
    print(f'\n[2] Chrome（通道 A 前提）\n  {ok(ch)} {ch or "未找到，通道 A 不可用"}')
    if not ch:
        bad += 1
    try:
        import subprocess
        v = subprocess.run(['node', '-v'], capture_output=True, text=True).stdout.strip()
        print(f'  {ok(bool(v))} Node {v or "未安装，grab_cellpics.js 不可用"}')
        if not v:
            bad += 1
    except Exception:
        print('  ✗ Node 未安装')
        bad += 1

    # 3) 池里 ID 覆盖
    pool = Path(a.pool)
    ids = []
    if pool.exists():
        for line in pool.open(encoding='utf-8'):
            try:
                r = json.loads(line)
            except Exception:
                continue
            i = str(r.get('产品图片') or '').strip()
            if i:
                ids.append(i)
        ids = list(dict.fromkeys(ids))
    print(f'\n[3] 产品池 {pool}: {len(ids)} 个唯一 DISPIMG ID')
    if not ids:
        print('  [提示] 池里没有「产品图片」字段：要么还没跑 extract_pool.py，要么源册本身没有 DISPIMG 公式')
    origin_dir = Path(str(a.clean)).parent / 'pics_origin'
    dirs = [('原件原图', origin_dir), ('在线导图(裁边)', Path(a.clean)), ('在线导图(原始)', Path(a.pics))]
    # 快照缓存（2026-11-18 起图片跟着快照走，换工作目录也命中）
    snap_root = Path.home() / '.workbuddy' / 'cache' / 'product-combo-generator' / 'snapshots'
    if snap_root.exists():
        for d in sorted(snap_root.iterdir()):
            if not d.is_dir():
                continue
            dirs.append((f'快照真原图 {d.name}', d / 'pics_origin'))
            dirs.append((f'快照在线图 {d.name}', d / 'pics'))
    have_set, have = set(), 0
    for label, dd in dirs:
        if not dd.exists():
            print(f'  · {dd} 不存在')
            continue
        got = {p.stem for p in dd.glob('ID_*') if p.stat().st_size > 800}
        print(f'  · {dd} 已有 {len(got)} 张（{label}）')
        have_set |= got
    if ids:
        hit = len(have_set & set(ids))
        have = hit
        print(f'  {ok(hit >= len(ids))} 池内 ID 已覆盖 {hit} / {len(ids)}'
              f'（缺 {max(0, len(ids) - hit)}）')

    # 4) 源册有无图片实体 + 有没有原始件（真高清的唯一来源）
    print('\n[4] 源册图片实体 / 原始件')
    cfg = SKILL / 'assets' / 'sources.config.json'
    st = Path.home() / '.workbuddy' / 'cache' / 'product-combo-generator' / 'state.json'
    src = None
    if st.exists():
        try:
            items = json.loads(st.read_text(encoding='utf-8')).get('items', {})
            src = next((v.get('path') for v in items.values() if v.get('path')), None)
        except Exception:
            pass
    # 原始件优先看：它才是真高清的来源
    origin = None
    try:
        items = json.loads(st.read_text(encoding='utf-8')).get('items', {}) if st.exists() else {}
        for tg, v in items.items():
            o = (v or {}).get('origin') or {}
            if o.get('path') and Path(o['path']).exists() and int(o.get('media') or 0) > 0:
                origin = (tg, Path(o['path']), o)
                break
    except Exception:
        pass
    if origin:
        tg, p_o, o = origin
        kind = o.get('kind') or ('et' if p_o.suffix.lower() in ('.et', '.ett') else 'xlsx')
        print(f'  ✓ 原始件已登记：{p_o.name}（{p_o.stat().st_size / 1e6:.0f} MB，{kind} 内核，'
              f'内嵌原图 {o.get("media")} 张，附件引用 {o.get("ext_refs", 0)} 张）')
        print(f'    → {o.get("pics_dir") or origin_dir} 里已有真原图；fetch_pics 会自动跳过这部分')
    else:
        n_snap = 0
        if snap_root.exists():
            for d in snap_root.iterdir():
                if (d / 'pics_origin').exists():
                    n_snap += len([p for p in (d / 'pics_origin').glob('ID_*') if p.stat().st_size > 800])
        if n_snap:
            print(f'  ✓ 快照里已有真原图 {n_snap} 张（{snap_root}），fetch_pics 会直接命中')
        else:
            print('  · 没有原始件。在线导图只有 100–260px；要真高清先取原件：')
            print('    python scripts/sync_snapshot.py --status')
            print('    python scripts/sync_snapshot.py --dl A="<kdocs download_file 给的 url>" --work build --login')

    if src and Path(src).exists():
        import zipfile
        with zipfile.ZipFile(src) as z:
            media = [n for n in z.namelist() if '/media/' in n]
            ci = 'xl/cellimages.xml' in z.namelist()
        mb = Path(src).stat().st_size / 1e6
        if media or ci:
            print(f'  ✓ {Path(src).name}（{mb:.1f}MB）：media {len(media)} 张，cellimages={"有" if ci else "无"} → 通道 B 够用（原图字节），不必抓图')
        else:
            print(f'  · {Path(src).name}（{mb:.1f}MB）：media 0 张 / cellimages 无 → kdocs 导出件，图片字节没导出')
            if not origin:
                print('    → 只能在线导图（100–260px），或先按上面取原始件（几十~几百 MB，含真原图）')
    else:
        print(f'  · 没找到缓存源册（{cfg.name} 里的 url 需先 refresh_sources.py 拉取）')

    # 5) 下一步
    print('\n[5] 下一步')
    if not ids:
        print('  python scripts/extract_pool.py --config <价册> ...   # 先出产品池')
    elif have >= len(ids):
        print('  图齐了。直接渲染（快照真原图必须排第一，那是真原图）：')
        print('  python scripts/render_combo.py ... --pics <snapshots/TAG/pics_origin>,build/pics_clean,build/pics')
        print('  # 直接用流水线更省事：python scripts/run_pipeline.py --rules build/rules.json --work build')
    else:
        print('  缺图，一条命令补齐（先吃快照缓存，只在线补缺的，抓到的回写缓存）：')
        print('  python scripts/fetch_pics.py --work build')
        print('  # 只补某几张表：加 --sheet "表名"；工作目录重抓：--force（快照缓存不删）')
        print('  # 想拿比缩略图更清的原图：先补一版原件到快照')
        print('  #   python scripts/sync_snapshot.py --dl A="<签名地址>" --work build --login')
        print('  注：grab 会跳过已有图，重跑只补缺的；大表可分表跑 --sheet "表名"')

    print('\n结论：' + ('前置条件齐了' if bad == 0 else f'缺 {bad} 项前置条件'), end='')
    if bad == 0:
        if not ids:
            print('；但产品池还没有图片 ID，先跑 extract_pool.py')
        elif have >= len(ids):
            print('；图片已全覆盖，可直接渲染')
        else:
            print(f'；但图片只抓了 {have}/{len(ids)}，按第 5 步补齐再渲染')
    else:
        print()
    return 0 if bad == 0 else 1


if __name__ == '__main__':
    sys.exit(main())
