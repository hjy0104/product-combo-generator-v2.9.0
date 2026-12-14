# -*- coding: utf-8 -*-
"""一条命令把本单需要的产品图片抓齐：plan → grab → clean → 覆盖率体检

为什么要有它：
    价册是在线文档导出的 xlsx，**导出件里没有图片字节**（xl/media 与 cellimages 都是空的），
    只有 `_xlfn.DISPIMG("ID_xxx",1)` 公式和图片 ID。图片必须回在线文档逐格导出来。
    以前这四步要人工照抄，漏一步的典型症状就是交付表整列空白 / 满屏 `[warn] 图片索引缺失`。

它只抓**本单真正用到的 ID**（从 build/products.jsonl 取），不是把 1500 格全扫一遍，
所以通常 1–3 分钟能跑完；已存在的图自动跳过，重跑只补缺的。

用法：
    python scripts/fetch_pics.py --work build
    python scripts/fetch_pics.py --work build --strict       # 缺图即失败（流水线用）
    python scripts/fetch_pics.py --work build --force        # 全部重抓
    python scripts/fetch_pics.py --work build --dry-run      # 只打印要跑的命令
    python scripts/fetch_pics.py --work build --sheet 法布朗 --sheet 国济堂

退出码：0 = 已覆盖（或无所谓）；1 = --strict 下有缺图；2 = 前置缺失（源册/链接/Node 不在）
"""
import argparse
import json
import os
import subprocess
import sys
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
except Exception:
    pass

HERE = Path(__file__).resolve().parent
SKILL = HERE.parent
CACHE = Path.home() / '.workbuddy' / 'cache' / 'product-combo-generator'


def read_pool_ids(pool: Path):
    """→ [(id, 品牌, 品名)]，按 ID 去重保序"""
    out, seen = [], set()
    if not pool.exists():
        return out
    for line in pool.open(encoding='utf-8'):
        try:
            r = json.loads(line)
        except Exception:
            continue
        i = str(r.get('产品图片') or '').strip()
        if not i or i in seen:
            continue
        seen.add(i)
        out.append((i, str(r.get('品牌') or ''), str(r.get('品名') or '')))
    return out


def resolve_xlsx(work: Path, override: str):
    """源册优先级：--xlsx > work/source_paths.json > 缓存 state.json"""
    if override:
        p = Path(override).expanduser()
        return p if p.exists() else None
    sp = work / 'source_paths.json'
    if sp.exists():
        try:
            paths = json.loads(sp.read_text(encoding='utf-8'))
            cands = [Path(v) for v in paths.values() if str(v).lower().endswith(('.xlsx', '.xlsm'))]
            cands = [p for p in cands if p.exists()]
            if cands:
                return max(cands, key=lambda p: p.stat().st_size)
        except Exception:
            pass
    st = CACHE / 'state.json'
    if st.exists():
        try:
            items = json.loads(st.read_text(encoding='utf-8')).get('items', {})
            cands = [Path(v['path']) for v in items.values() if v.get('path') and Path(v['path']).exists()]
            if cands:
                return max(cands, key=lambda p: p.stat().st_size)
        except Exception:
            pass
    return None


def resolve_url(xlsx: Path, override: str):
    """分享链接：--url > 与源册同名的 sources.config 项"""
    if override:
        return override
    cfg = SKILL / 'assets' / 'sources.config.json'
    try:
        items = json.loads(cfg.read_text(encoding='utf-8')).get('items', {})
    except Exception:
        return ''
    for v in items.values():
        c = v.get('cache')
        if c and xlsx and Path(c).stem.replace('-', '') in xlsx.stem.replace('-', ''):
            return v.get('url') or ''
    for v in items.values():
        if v.get('url'):
            return v['url']
    return ''


def have_ids(*dirs):
    got = set()
    for d in dirs:
        dd = Path(d)
        if not dd.exists():
            continue
        for p in dd.glob('ID_*'):
            if p.suffix.lower() in ('.png', '.jpg', '.jpeg', '.webp') and p.stat().st_size > 800:
                got.add(p.stem)
    return got


# ---------------- 快照图片缓存（跨任务复用，别再每个工作目录重扒一遍） ----------------
SNAP_ROOT = CACHE / 'snapshots'


def cache_dirs(work: Path):
    """→ (origin_dirs, online_dirs, write_dir)

    优先级：<work>/pic_dirs.json（sync_snapshot.py 写的）> 直接扫 ~/.workbuddy/cache/.../snapshots/
    图片缓存在快照目录里，所以换个 build 目录、换台会话都还在；write_dir 是新抓的图要回写的地方。
    """
    origin, online, write_dir, tag = [], [], None, None
    work = Path(work)
    pj = work / 'pic_dirs.json'
    items = []
    if pj.exists():
        try:
            items = json.loads(pj.read_text(encoding='utf-8')).get('items') or []
        except Exception:
            items = []
    for it in items:
        o, n = Path(it.get('pics_origin') or ''), Path(it.get('pics') or '')
        if str(o) and o.exists():
            origin.append(o)
        if str(n):
            online.append(n)
            if write_dir is None:
                write_dir, tag = n, it.get('tag')
    # 没写 pic_dirs.json（--skip-extract / 手工跑）时直接扫快照根目录
    if SNAP_ROOT.exists() and not origin:
        for d in sorted(SNAP_ROOT.iterdir()):
            if not d.is_dir():
                continue
            o, n = d / 'pics_origin', d / 'pics'
            if o.exists():
                origin.append(o)
            if n.exists():
                online.append(n)
                if write_dir is None:
                    write_dir, tag = n, d.name
    if write_dir is None and SNAP_ROOT.exists():
        subs = [d for d in SNAP_ROOT.iterdir() if d.is_dir()]
        if len(subs) == 1:
            write_dir = subs[0] / 'pics'
            tag = subs[0].name
    if write_dir is not None:
        write_dir.mkdir(parents=True, exist_ok=True)
    return origin, online, write_dir, tag


def push_cache(src_dirs, write_dir):
    """把这次新抓的图回写快照缓存：只补缺的，不覆盖已有（已有的可能是原件原图）"""
    if not write_dir:
        return 0
    n = 0
    have = {p.stem for p in Path(write_dir).glob('ID_*')}
    for d in src_dirs:
        d = Path(d)
        if not d.exists():
            continue
        for p in d.glob('ID_*'):
            if p.suffix.lower() not in ('.png', '.jpg', '.jpeg', '.webp'):
                continue
            if p.stat().st_size <= 800 or p.stem in have:
                continue
            try:
                import shutil
                shutil.copy2(p, Path(write_dir) / p.name)
                have.add(p.stem)
                n += 1
            except OSError:
                pass
    return n


def origin_pics(work: Path):
    """→ (tag, 目录) 原件里已抽出的真原图所在目录（state 登记过或目录里已有图）"""
    d = work / 'pics_origin'
    tag = None
    st = CACHE / 'state.json'
    if st.exists():
        try:
            items = json.loads(st.read_text(encoding='utf-8')).get('items', {})
            for tg, ent in items.items():
                o = (ent or {}).get('origin') or {}
                if o.get('pics_dir') and Path(o['pics_dir']).exists():
                    d, tag = Path(o['pics_dir']), tg
                    break
        except Exception:
            pass
    n = len(list(d.glob('ID_*'))) if d.exists() else 0
    return (tag or 'A'), d, n


def call(cmd, dry):
    print('▶ ' + ' '.join(str(c) for c in cmd), flush=True)
    if dry:
        return 0
    return subprocess.run(cmd).returncode


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--work', default='build')
    ap.add_argument('--pool', default='', help='产品池（默认 <work>/products.jsonl）')
    ap.add_argument('--pics', default='', help='原始导图目录（默认 <work>/pics）')
    ap.add_argument('--clean', default='', help='清洗后目录（默认 <work>/pics_clean）')
    ap.add_argument('--xlsx', default='', help='价册 xlsx（默认自动找最新的缓存源册）')
    ap.add_argument('--url', default='', help='在线文档分享链接（默认取 assets/sources.config.json）')
    ap.add_argument('--sheet', action='append', default=[], help='只处理这些表，可重复')
    ap.add_argument('--strict', action='store_true', help='有缺图就退出码 1')
    ap.add_argument('--force', action='store_true', help='忽略已有图，全部重抓')
    ap.add_argument('--no-clean', action='store_true', help='只导图不裁边')
    ap.add_argument('--no-origin', action='store_true', help='无视原始件，强制走在线导图')
    ap.add_argument('--no-cache', action='store_true',
                    help='不读写快照图片缓存（调试用；正常别加，加了就每个工作目录都要重扒）')
    ap.add_argument('--dry-run', action='store_true')
    a = ap.parse_args()

    work = Path(a.work)
    pool = Path(a.pool) if a.pool else work / 'products.jsonl'
    pics = Path(a.pics) if a.pics else work / 'pics'
    clean_dir = Path(a.clean) if a.clean else work / 'pics_clean'
    plan = work / 'pics_plan.json'
    need_txt = work / 'need_ids.txt'

    ids = read_pool_ids(pool)
    if not ids:
        print(f'[中止] {pool} 里没有「产品图片」ID。先跑 extract_pool.py 出产品池'
              f'（或源册本身没有 DISPIMG 公式）。')
        return 2

    if a.force:
        # --force 只清工作目录里的导图，不动快照缓存（原件原图很贵，别一键删掉）
        for d in (pics, clean_dir):
            if d.exists():
                for p in d.glob('ID_*'):
                    try:
                        p.unlink()
                    except OSError:
                        pass
        print('[强制] 已清空工作目录里的导图；快照缓存保留（原件原图不重抽）')

    tag0, origin_dir, n_origin = origin_pics(work)
    c_origin, c_online, write_dir, c_tag = (([], [], None, None) if a.no_cache
                                            else cache_dirs(work))
    if c_origin or c_online:
        print(f'[快照缓存] 原件原图 {len(c_origin)} 个目录 / 在线导图 {len(c_online)} 个目录'
              f'（回写位置：{write_dir or "-"}）')
    got = have_ids(origin_dir, *c_origin, clean_dir, pics, *c_online)
    missing = [x for x in ids if x[0] not in got]
    n_origin_all = len(have_ids(origin_dir, *c_origin))
    print(f'产品池需要 {len(ids)} 个 DISPIMG ID；本地已有 {len(ids) - len(missing)}'
          f'（快照/工作目录里的原件原图共 {n_origin_all} 张），缺 {len(missing)}')
    if not missing:
        print('图已齐，无需抓取（全部命中快照缓存/工作目录）。')
        print('渲染用 --pics ' + ','.join(str(x) for x in
                                         list(c_origin) + [origin_dir] + list(c_online)
                                         + [clean_dir, pics]))
        return 0

    if not a.no_origin and n_origin == 0 and not c_origin:
        print('[提示] 还没有原始件（真原图）。在线导图只有 100–260px；原件 6 秒能抽上百 MB 原图：')
        print(f'       python scripts/sync_snapshot.py --status')
        print(f'       python scripts/sync_snapshot.py --dl {tag0}="<签名地址>" --work {work} --login')

    xlsx = resolve_xlsx(work, a.xlsx)
    if not xlsx:
        print('[中止] 找不到价册 xlsx。先 refresh_sources.py 拉取/登记，或 --xlsx 指定。')
        return 2
    url = resolve_url(xlsx, a.url)
    if not url:
        print('[中止] 没有在线文档链接：传 --url，或在 assets/sources.config.json 填 items[].url')
        return 2

    # 源册若是 kdocs「导出为 Excel」的产物，图片字节压根没导出，只能在线导图（清晰度受源图限制）。
    # 同一份文档的**原始件**通常几十到几百 MB，里面才有原图；能拿到就走通道 0，图会明显更清。
    try:
        import zipfile
        with zipfile.ZipFile(xlsx) as z:
            names = z.namelist()
            has_media = any('/media/' in n for n in names) or 'xl/cellimages.xml' in names
        mb = xlsx.stat().st_size / 1e6
    except Exception:
        has_media, mb = False, 0
    if not has_media:
        print(f'[源册] {xlsx.name}（{mb:.1f}MB）不含图片实体（kdocs 导出件）→ 走快照缓存，'
              f'缺的才在线导图（单个 ID 上限就是源图 100–260px）')
        if not a.no_origin and not c_origin:
            print(f'       真原图在原件里（WPS .et 内核，实测 700–1200px/200–400KB）：'
                  f'python scripts/sync_snapshot.py --dl {tag0}="<签名地址>" --work {work}')
    node = 'node'
    try:
        subprocess.run([node, '-v'], capture_output=True, check=True)
    except Exception:
        print('[中止] 本机没有 node，grab_cellpics.js 跑不了（通道 A 不可用）')
        return 2

    need_txt.parent.mkdir(parents=True, exist_ok=True)
    need_txt.write_text('\n'.join(x[0] for x in missing), encoding='utf-8')

    # 1) 出清单（只要本单缺的那些 ID）
    rc = call([sys.executable, str(HERE / 'plan_cellpics.py'), '--xlsx', str(xlsx),
               '--out', str(plan), '--only', str(need_txt)], a.dry_run)
    if rc != 0:
        print('[中止] plan_cellpics.py 失败')
        return rc

    # 2) 在线逐格导图
    cmd = [node, str(HERE / 'grab_cellpics.js'), '--plan', str(plan), '--out', str(pics), '--url', url]
    for s in a.sheet:
        cmd += ['--sheet', s]
    rc = call(cmd, a.dry_run)
    if rc != 0:
        print('[警告] grab 有失败（见上）；继续清洗已抓到的部分，缺的会列在最后')

    # 3) 裁边（不重采样）
    if not a.no_clean:
        rc2 = call([sys.executable, str(HERE / 'clean_cellpics.py'), '--src', str(pics),
                    '--dst', str(clean_dir)], a.dry_run)
        if rc2 != 0:
            print('[警告] clean_cellpics.py 失败，渲染会退回用未裁边的导图')

    # 4) 回写快照缓存：下个任务/下个工作目录直接命中，不再重扒这几个 ID
    if not a.no_cache and not a.dry_run:
        n = push_cache([clean_dir, pics], write_dir)
        if n:
            print(f'[缓存] 新抓的 {n} 张已回写快照 {write_dir}（下次直接命中，不用再联网）')

    # 5) 覆盖率体检
    got = have_ids(origin_dir, *c_origin, clean_dir, pics, *c_online)
    missing = [x for x in ids if x[0] not in got]
    n_o = len([x for x in ids if x[0] in have_ids(origin_dir, *c_origin)])
    n_c = len([x for x in ids if x[0] in have_ids(clean_dir, pics, *c_online)])
    print('\n== 图片覆盖 == {}/{}（原件原图 {} + 在线导图 {}）'.format(
        len(ids) - len(missing), len(ids), n_o, n_c))
    if missing:
        print('缺 {} 个，按品牌列前 20 条：'.format(len(missing)))
        for i, b, n in missing[:20]:
            print(f'  {i}  {b} {n}')
        print('补齐办法：重跑本命令（已成功的跳过）；仍失败则分表跑 --sheet 表名，'
              '或见 SKILL.md「产品图片」排错表（灰底占位 = 没滚进视口，超时 = 分表）')
        if a.strict:
            return 1
    else:
        print('全部命中，可渲染。')
    return 0


if __name__ == '__main__':
    sys.exit(main())
