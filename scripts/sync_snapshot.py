# -*- coding: utf-8 -*-
"""本地价册快照：每 2 小时拉一版、**覆盖**旧版，数据与图片一起落盘，之后所有计算都读本地

为什么改成这样（用户 2026-11-18 明确要求）：
    · 价册是在线文档，但每次任务都现拉现扒太不稳：导出件没有图片字节，
      回在线文档逐格导图又常受登录态/懒加载/超时影响（"有时候扒不下来"）。
    · 所以改成**镜像**模式：每 2 小时把两册各拉一版 xlsx 落到本机快照目录，
      下个 2 小时再拉时直接覆盖同名文件；任务期间只读本地快照，不碰网络。
    · 图片不再是「一次性的工作目录产物」，而是**跟着快照一起缓存**：
      原件里的真原图抽一次就留在快照目录里，下个任务、换个工作空间都还在，
      不用重新扒，也不会因为换了 build 目录就又变回 100–260px 的缩略图。

快照目录（跨任务共享，位于 ~/.workbuddy/cache/product-combo-generator/snapshots/）：

    snapshots/A/
        current.xlsx        当前快照（每次刷新覆盖；上一版可留 prev.xlsx）
        meta.json           拉取时间 / sha1 / 大小 / 来源 / 历史
        origin/             原件（WPS .et，几十~几百 MB，含真原图；可选）
        pics_origin/        原件抽出的真原图（700–1200px）
        pics/               在线导图缓存（在线补抓的结果回写到这里）

取数通道（--auto 时按顺序自动降级）：
    ⓪ 浏览器通道（主力）：kdocs_pull.js 用专用 Chrome profile 的登录态，走
       GET /api/v3/office/file/<fid>/download → asynctasks 轮询 → 拿签名地址下载导出件。
       导出件存在服务器 /tmp，不在用户云盘堆副本；B 册导出件 1.1GB，自带 1422 张真原图。
    ① 直连下载：配置里 url 是直链时可用（kdocs 分享链接只返回登录页，通常失败）
    ② --from / --dl：手上的文件或签名地址，手工落盘

用法：
    python scripts/sync_snapshot.py --status                     # 看两册快照状态
    python scripts/sync_snapshot.py --auto --work build          # 按 2 小时 TTL 决定是否刷新
    python scripts/sync_snapshot.py --auto --work build --force  # 无视 TTL，强制拉一版并覆盖
    python scripts/sync_snapshot.py --auto --work build --tags A # 只刷春节特刊

    # 手上已经有文件（kdocs 导出 / 浏览器下载 / 用户手动下载）→ 交给它落盘
    python scripts/sync_snapshot.py --from A="D:/下载/春节特刊.xlsx" --work build
    # 想同时把真原图也换掉（原件 159MB，含 700–1200px 原图）
    python scripts/sync_snapshot.py --origin A="D:/下载/春节特刊.et" --work build
    # 有签名下载地址时（kdocs download_file 给的 url）：直接拉原件
    python scripts/sync_snapshot.py --dl A="https://ksc-bj.ag.wps.cn/api/object/2_xxx" --work build --login

    python scripts/sync_snapshot.py --paths --work build          # 只输出给流水线用的路径

退出码：0 正常 / 2 参数或环境问题 / 3 需要刷新但拿不到新文件
"""
import argparse
import hashlib
import json
import shutil
import subprocess
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
except Exception:
    pass

HERE = Path(__file__).resolve().parent
SKILL = HERE.parent
CACHE = Path.home() / '.workbuddy' / 'cache' / 'product-combo-generator'
SNAP = CACHE / 'snapshots'
STATE = CACHE / 'state.json'
CONFIG = SKILL / 'assets' / 'sources.config.json'
DEFAULT_TTL = 2.0
KEEP_PREV = False          # 默认只留当前这一版（用户要求「覆盖旧文件」）；--keep-prev 才留 prev.xlsx
sys.path.insert(0, str(HERE))

import et_images as ET          # noqa: E402
import refresh_sources as RS    # noqa: E402  复用 is_xlsx / try_download / 终端宽度


# ---------------- 基础 ----------------
def now():
    return datetime.now().astimezone()


def iso(dt):
    return dt.isoformat(timespec='seconds')


def parse_iso(s):
    if not s:
        return None
    try:
        dt = datetime.fromisoformat(str(s))
    except ValueError:
        return None
    return dt if dt.tzinfo else dt.replace(tzinfo=now().tzinfo)


def human_age(h):
    if h is None:
        return '未知'
    if h < 1:
        return f'{h * 60:.0f} 分钟前'
    if h < 48:
        return f'{h:.1f} 小时前'
    return f'{h / 24:.1f} 天前'


def load_json(p, default=None):
    try:
        return json.loads(Path(p).read_text(encoding='utf-8'))
    except (OSError, ValueError):
        return default


def save_json(p, obj):
    p = Path(p)
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_suffix(p.suffix + '.tmp')
    tmp.write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding='utf-8')
    tmp.replace(p)


def sha1_of(p):
    h = hashlib.sha1()
    with open(p, 'rb') as f:
        for b in iter(lambda: f.read(1 << 20), b''):
            h.update(b)
    return h.hexdigest()


# ---------------- 配置 / 目录 ----------------
def cfg_items():
    cfg = load_json(CONFIG, {}) or {}
    out = {}
    for tag, v in (cfg.get('items') or {}).items():
        v = dict(v or {})
        v['tag'] = tag
        v.setdefault('name', tag)
        v.setdefault('cache', f'{tag}.xlsx')
        v.setdefault('required', True)
        out[str(tag).upper()] = v
    return cfg, out


def snap_dir(tag):
    return SNAP / str(tag).upper()


def snap_xlsx(tag):
    return snap_dir(tag) / 'current.xlsx'


def snap_pics_origin(tag):
    return snap_dir(tag) / 'pics_origin'


def snap_pics_online(tag):
    return snap_dir(tag) / 'pics'


def read_meta(tag):
    return load_json(snap_dir(tag) / 'meta.json', {}) or {}


def pic_count(d):
    d = Path(d)
    if not d.exists():
        return 0
    return sum(1 for p in d.glob('ID_*')
               if p.suffix.lower() in ('.png', '.jpg', '.jpeg', '.webp', '.bmp')
               and p.stat().st_size > 800)


def state_of(tag, ttl):
    """→ dict(age, status, path, meta)  status: FRESH / STALE / MISSING"""
    meta = read_meta(tag)
    x = snap_xlsx(tag)
    path = x if x.exists() else None
    ts = parse_iso(meta.get('fetched_at'))
    if path and not ts:
        ts = datetime.fromtimestamp(x.stat().st_mtime).astimezone()
    age = (now() - ts).total_seconds() / 3600 if ts else None
    if not path:
        status = 'MISSING'
    elif age is not None and age > ttl:
        status = 'STALE'
    else:
        status = 'FRESH'
    return {'tag': tag, 'age': age, 'status': status, 'path': path, 'meta': meta}


# ---------------- 迁移老缓存 ----------------
def migrate_legacy(tag, it):
    """把旧的平铺缓存（CACHE/A-xxx.xlsx、CACHE/xxx-原件.et）收进快照目录，避免重复下载"""
    changed = False
    x = snap_xlsx(tag)
    legacy_x = CACHE / it.get('cache', f'{tag}.xlsx')
    if not x.exists() and legacy_x.exists() and RS.is_xlsx(legacy_x):
        snap_dir(tag).mkdir(parents=True, exist_ok=True)
        shutil.copy2(legacy_x, x)
        meta = read_meta(tag)
        meta.update({'tag': tag, 'name': it.get('name', tag), 'fetched_at': iso(now()),
                     'method': 'migrate-legacy', 'size': x.stat().st_size,
                     'sha1': sha1_of(x), 'migrated_from': str(legacy_x)})
        save_json(snap_dir(tag) / 'meta.json', meta)
        print(f'[迁移] {legacy_x.name} → {x}（旧缓存收进快照目录，未重新下载）')
        changed = True
    # 老原件
    for cand in CACHE.glob(Path(it.get('cache', tag)).stem + '-原件.*'):
        dst = snap_dir(tag) / 'origin' / cand.name
        if not dst.exists():
            dst.parent.mkdir(parents=True, exist_ok=True)
            print(f'[迁移] {cand.name}（{cand.stat().st_size / 1e6:.0f} MB）→ {dst.parent}')
            shutil.move(str(cand), str(dst))
            meta = read_meta(tag)
            meta.setdefault('origin', {}).update({'path': str(dst), 'size': dst.stat().st_size})
            save_json(snap_dir(tag) / 'meta.json', meta)
            changed = True
    return changed


# ---------------- 落盘：数据（xlsx） ----------------
def inspect_xlsx(p):
    """→ dict(has_media, mb, sheets)"""
    info = {'has_media': False, 'mb': 0, 'sheets': 0}
    try:
        import zipfile
        with zipfile.ZipFile(p) as z:
            names = z.namelist()
            info['has_media'] = (any('/media/' in n for n in names)
                                 and any(n.lower() == 'xl/cellimages.xml' for n in names))
        info['mb'] = p.stat().st_size / 1e6
    except Exception:
        pass
    return info


def adopt_xlsx(tag, it, src, method, with_pics=True):
    """把 src 落成当前快照（覆盖），有图片实体时顺手抽原图到 pics_origin"""
    src = Path(src).expanduser()
    if not src.exists():
        print(f'[错误] 文件不存在：{src}')
        return None
    if not RS.is_xlsx(src):
        print(f'[错误] 不是有效的 xlsx：{src}（.et 原件请走 --origin）')
        return None
    d = snap_dir(tag)
    d.mkdir(parents=True, exist_ok=True)
    dst = snap_xlsx(tag)
    meta = read_meta(tag)
    new_sha = sha1_of(src)
    same = bool(meta.get('sha1')) and meta['sha1'] == new_sha
    info = inspect_xlsx(src)

    if dst.exists() and dst.resolve() != src.resolve():
        if same:
            print(f'[不变] {tag} 新文件与当前快照字节一致（线上这段时间没改），仍按刷新时间覆盖登记')
        if KEEP_PREV:
            shutil.copy2(dst, d / 'prev.xlsx')      # 只留上一版，够回滚/对比
    if src.resolve() != dst.resolve():
        tmp = d / 'current.xlsx.tmp'
        shutil.copy2(src, tmp)
        tmp.replace(dst)

    pics = {'origin': 0, 'ext': 0}
    if with_pics and info['has_media']:
        st = ET.extract(dst, snap_pics_origin(tag), verbose=False)
        pics = {'origin': st['ok'], 'ext': len(st['ext_refs'])}

    hist = (meta.get('history') or [])[-11:]
    hist.append({'at': iso(now()), 'sha1': new_sha, 'size': dst.stat().st_size,
                 'method': method, 'from': str(src)})
    meta.update({'tag': tag, 'name': it.get('name', tag),
                 'fetched_at': iso(now()), 'method': method,
                 'size': dst.stat().st_size, 'sha1': new_sha,
                 'source_name': src.name, 'has_media': info['has_media'],
                 'history': hist, 'times_fetched': int(meta.get('times_fetched', 0)) + 1})
    save_json(d / 'meta.json', meta)
    sync_global_state(tag, it, meta, dst)

    print(f'[已覆盖] {tag} {it.get("name", "")} → {dst} '
          f'（{dst.stat().st_size / 1e6:.1f} MB，第 {meta["times_fetched"]} 次，method={method}）')
    if info['has_media']:
        print(f'  源册自带图片实体：抽出原图 {pics["origin"]} 张到 {snap_pics_origin(tag)}')
    else:
        print('  源册不含图片字节（kdocs 导出件）→ 图片走快照里的 pics_origin/pics 缓存，'
              '缺的才在线补（fetch_pics 一条命令）')
    return meta


def adopt_origin(tag, it, src, method):
    """原件（WPS .et 或带图 xlsx）→ 抽真原图进快照的 pics_origin"""
    src = Path(src).expanduser()
    if not src.exists():
        print(f'[错误] 文件不存在：{src}')
        return None
    d = snap_dir(tag) / 'origin'
    d.mkdir(parents=True, exist_ok=True)
    dst = d / src.name
    if src.resolve() != dst.resolve():
        tmp = dst.with_suffix(dst.suffix + '.tmp')
        shutil.copy2(src, tmp)
        tmp.replace(dst)
    kind = 'et' if ET.is_cfb(dst) else 'xlsx'
    try:
        local, ext = ET.pic_map(dst)
    except Exception as e:
        print(f'[错误] 原件解析失败：{e}')
        return None
    if not local:
        print(f'[错误] 这份文件里没有可解出的内嵌原图（{kind}）：'
              f'可能拿到的是导出件，不是原件')
        return None
    st = ET.extract(dst, snap_pics_origin(tag), verbose=False)
    meta = read_meta(tag)
    meta['origin'] = {'path': str(dst), 'size': dst.stat().st_size, 'kind': kind,
                      'media': len(local), 'ext_refs': len(ext),
                      'pics_dir': str(snap_pics_origin(tag)),
                      'fetched_at': iso(now()), 'method': method}
    save_json(snap_dir(tag) / 'meta.json', meta)
    print(f'[原件] {tag} {dst.name}（{dst.stat().st_size / 1e6:.0f} MB，{kind}）：'
          f'内嵌原图 {len(local)} / 附件引用 {len(ext)} → 抽出 {st["ok"]} 张到 '
          f'{snap_pics_origin(tag)}')
    if ext:
        print(f'  那 {len(ext)} 张是附件引用，源文档自身只有 ~120px，交给在线导图')
    return meta


# ---------------- 同步到全局 state（保持旧脚本兼容） ----------------
def sync_global_state(tag, it, meta, dst):
    st = load_json(STATE, {}) or {}
    st.setdefault('items', {})
    ent = dict(st['items'].get(tag) or {})
    ent.update({'tag': tag, 'name': it.get('name', tag), 'path': str(dst),
                'url': it.get('url', ''), 'fetched_at': meta['fetched_at'],
                'method': meta.get('method', 'snapshot'),
                'size': meta.get('size', 0), 'sha1': meta.get('sha1', ''),
                'times_fetched': meta.get('times_fetched', 0),
                'snapshot': str(snap_dir(tag))})
    # origin 段不许被覆盖掉（老 bug：--mark 会把它抹掉，导致原图找不到）
    if meta.get('origin'):
        ent['origin'] = meta['origin']
    st['items'][tag] = ent
    save_json(STATE, st)


# ---------------- 刷新 ----------------
def pull_kdocs(tag, it, login=False, cdp='', timeout=900):
    """浏览器通道：用专用 profile 的登录态，走 kdocs 的异步导出接口，把表格下回本地。

    这是「每 2 小时自动覆盖一版」真正能跑通的那条路：
    分享链接没有匿名直链，直连只会拿到登录页；而浏览器里点「下载 / 导出为 Excel」本质是
      POST /api/v3/office/file/<fid>/async-export {format:xlsx, store_type:temp}
      → {task_id} → GET /api/v3/office/asynctasks/normal_export?id=… → data.url（签名地址）
    kdocs_pull.js 复刻了这三步。导出件存在服务器 /tmp 里，**不会在用户云盘堆副本**。

    实测（2026-11-18）：
      · A 册（2027春节特刊，.et 原生）：导出 528MB / 108 表 / 1437 张图，中位 136KB
      · B 册（2026全年品价册，.xlsx 原生）：导出 1122MB / 64 表 / 1422 张图
      两册导出件都自带 xl/media 真图 + xl/cellimages.xml 映射 → 数据和图片一次到手。
    """
    url = (it.get('url') or '').strip()
    if not url.lower().startswith('http'):
        return False, '配置里没有 http(s) 分享链接'
    js = HERE / 'kdocs_pull.js'
    if not js.exists():
        return False, '缺少 kdocs_pull.js'
    if not shutil.which('node'):
        return False, '本机没有 node，跑不了浏览器通道'
    d = snap_dir(tag)
    d.mkdir(parents=True, exist_ok=True)
    out = d / 'download.xlsx'
    cmd = ['node', str(js), '--share', url, '--out', str(out),
           '--mode', 'xlsx', '--timeout', str(max(180, int(timeout)))]
    if login:
        cmd.append('--login')
    if cdp:
        cmd += ['--cdp', cdp]
    print(f'  · 浏览器通道：{url}｜服务器生成导出件 + 下载（大表 2–4 分钟）')
    rc = subprocess.call(cmd, cwd=str(HERE))
    if rc != 0 or not out.exists():
        out.unlink(missing_ok=True)
        if rc == 3:
            return False, ('专用浏览器的金山文档登录态无效/已过期：先跑一次\n'
                           f'       node {js} --share "{url}" --out "{out}" --login\n'
                           '     （会开一个窗口扫码，登录态存专用 profile，之后免登录）')
        if rc == 4:
            return False, f'导出/下载超时（{timeout}s）：大表首次导出偏慢，可加大 --timeout'
        return False, f'浏览器通道失败（退出码 {rc}）'
    try:
        kind = 'et' if ET.is_cfb(out) else 'xlsx'
    except Exception:
        kind = 'xlsx'
    if kind == 'et':                       # 极少数文档原生就是 .et 且转档失败时
        meta = adopt_origin(tag, it, out, 'kdocs-browser')
    else:
        meta = adopt_xlsx(tag, it, out, 'kdocs-browser')
    out.unlink(missing_ok=True)
    return bool(meta), 'kdocs-browser' if meta else '落盘失败'


def pull_direct(tag, it):
    url = (it.get('url') or '').strip()
    if not url.lower().startswith('http'):
        return False, '配置里没有 http(s) 链接'
    d = snap_dir(tag)
    d.mkdir(parents=True, exist_ok=True)
    tmp = d / 'download.part'
    ok, info = RS.try_download(url, tmp)
    if not ok:
        tmp.unlink(missing_ok=True)
        return False, info
    adopt_xlsx(tag, it, tmp, 'direct-download')
    tmp.unlink(missing_ok=True)
    return True, info


def pull_origin_via_url(tag, it, dl, login, cdp, timeout):
    d = snap_dir(tag) / 'origin'
    d.mkdir(parents=True, exist_ok=True)
    out = d / f'{tag}-原件.et'
    cmd = [sys.executable, str(HERE / 'fetch_origin.py'), '--tag', tag,
           '--dl', dl, '--out', str(out),
           '--pics-dir', str(snap_pics_origin(tag)), '--no-mark']
    if login:
        cmd.append('--login')
    if cdp:
        cmd += ['--cdp', cdp]
    if timeout:
        cmd += ['--timeout', str(timeout)]
    print(f'▶ fetch_origin.py（拉原件到快照）')
    rc = subprocess.run(cmd).returncode
    if rc != 0:
        print(f'[警告] 原件没拉到（rc={rc}），数据快照不受影响，图片上限仍是 100–260px')
        return False
    # fetch_origin 已经抽过图；这里补一条 meta
    meta = read_meta(tag)
    local, ext = ({}, {})
    try:
        local, ext = ET.pic_map(out)
    except Exception:
        pass
    meta['origin'] = {'path': str(out), 'size': out.stat().st_size,
                      'kind': 'et' if ET.is_cfb(out) else 'xlsx',
                      'media': len(local), 'ext_refs': len(ext),
                      'pics_dir': str(snap_pics_origin(tag)),
                      'fetched_at': iso(now()), 'method': 'download_file'}
    save_json(snap_dir(tag) / 'meta.json', meta)
    st = load_json(STATE, {}) or {}
    if tag in (st.get('items') or {}):
        st['items'][tag]['origin'] = meta['origin']
        save_json(STATE, st)
    return True


# ---------------- 输出给流水线 ----------------
def write_for_pipeline(items, work, ttl):
    work = Path(work).resolve()
    work.mkdir(parents=True, exist_ok=True)
    paths, rows, pic_items = {}, [], []
    for tag in items:
        s = state_of(tag, ttl)
        x = s['path']
        if not x:
            continue
        paths[tag] = str(x)
        po, on = snap_pics_origin(tag), snap_pics_online(tag)
        rows.append({'tag': tag, 'name': items[tag].get('name', tag), 'path': str(x),
                     'status': s['status'],
                     'age_hours': None if s['age'] is None else round(s['age'], 2),
                     'ttl_hours': ttl, 'fetched_at': s['meta'].get('fetched_at'),
                     'method': s['meta'].get('method', ''), 'url': items[tag].get('url', ''),
                     'required': bool(items[tag].get('required', True)),
                     'sha1': s['meta'].get('sha1', ''),
                     'pics_origin': pic_count(po), 'pics_online': pic_count(on)})
        pic_items.append({'tag': tag, 'xlsx': str(x),
                          'pics_origin': str(po), 'pics': str(on),
                          'n_origin': pic_count(po), 'n_online': pic_count(on)})
    save_json(work / 'source_paths.json', paths)
    save_json(work / 'sources_snapshot.json',
              {'checked_at': iso(now()), 'ttl_hours': ttl, 'mode': 'mirror',
               'online': True, 'items': rows})
    save_json(work / 'pic_dirs.json',
              {'checked_at': iso(now()), 'ttl_hours': ttl, 'items': pic_items,
               'origin': [p['pics_origin'] for p in pic_items],
               'online': [p['pics'] for p in pic_items]})
    if paths:
        print('[路径] ' + '  '.join(f'{k}={v}' for k, v in paths.items()))
    for p in pic_items:
        print(f"[图片缓存] {p['tag']}：原件原图 {p['n_origin']} 张（{p['pics_origin']}）"
              f" + 在线导图 {p['n_online']} 张（{p['pics']}）")
    if rows:
        oldest = max(rows, key=lambda r: r['age_hours'] or 0)
        print(f"[快照] 最旧 {oldest['tag']} {human_age(oldest['age_hours'])}；"
              f"保鲜阈值 {ttl} 小时")
    return paths


def print_status(items, ttl):
    print(RS.pad('源', 4) + RS.pad('状态', 9) + RS.pad('快照时间', 21)
          + RS.pad('距今', 13) + RS.pad('数据', 12) + RS.pad('原件图', 9)
          + RS.pad('在线图', 9) + RS.pad('原件', 8) + '路径')
    bad = []
    for tag, it in items.items():
        s = state_of(tag, ttl)
        meta = s['meta']
        x = s['path']
        data = (f'{x.stat().st_size / 1e6:.1f} MB' if x
                else f'缺（旧缓存 {it.get("cache")}）')
        o = meta.get('origin') or {}
        print(RS.pad(tag, 4) + RS.pad(s['status'], 9)
              + RS.pad(str(meta.get('fetched_at') or '-')[:19], 21)
              + RS.pad(human_age(s['age']), 13) + RS.pad(data, 12)
              + RS.pad(str(pic_count(snap_pics_origin(tag))), 9)
              + RS.pad(str(pic_count(snap_pics_online(tag))), 9)
              + RS.pad('有' if o.get('path') else '无', 8)
              + (str(x) if x else '-'))
        if s['status'] != 'FRESH' and it.get('required', True):
            bad.append(tag)
    if bad:
        print(f"\n[需要刷新] {', '.join(bad)}（保鲜阈值 {ttl} 小时）")
        print('  python scripts/sync_snapshot.py --auto --work build')
    return 0 if not bad else 3


# ---------------- 处方 ----------------
def print_recipe(tags):
    print('\n[拿不到新文件] 按顺序试，任一条成功即可：')
    print('  ⓪ 浏览器通道（推荐，能全自动）：复用专用 Chrome profile 的登录态导出')
    print('     node scripts/kdocs_pull.js --share "<分享链接>" --out "<本地xlsx>" [--login]')
    print('     或直接：python scripts/sync_snapshot.py --auto --work build --login')
    print('  ① 有 kdocs download_file（签名地址）→ 走原件通道，图和数一起换：')
    print('     python scripts/sync_snapshot.py --dl '
          f'{tags[0]}="<签名url>" --work build')
    print('  ② 金山文档连接器/浏览器把文档导出为 Excel(.xlsx) → 落到本地后：')
    print(f'     python scripts/sync_snapshot.py --from {tags[0]}="<下载到的xlsx>" --work build')
    print('  ③ 用户手动：打开文档 → 右上「…」→ 下载为 Excel(.xlsx) → 同上 --from')
    print('登记完成后再跑 run_pipeline.py；快照会就地覆盖旧文件，不会堆版本。')


# ---------------- 主流程 ----------------
def parse_kv(vals, tags):
    out = {}
    for v in vals or []:
        if '=' in v:
            k, _, p = v.partition('=')
            out[k.strip().upper()] = p.strip().strip('"').strip("'")
        elif len(tags) == 1:
            out[tags[0]] = v.strip().strip('"').strip("'")
        else:
            print(f'[错误] 多个源时必须写成 TAG=路径：{v}')
            sys.exit(2)
    return out


def main():
    ap = argparse.ArgumentParser(description='本地价册快照（每 2 小时一版，覆盖旧版）')
    ap.add_argument('--config', default='')
    ap.add_argument('--cache-dir', default='')
    ap.add_argument('--ttl', '--max-age-hours', dest='ttl', type=float, default=None)
    ap.add_argument('--tags', default='', help='只处理这些源（逗号分隔）')
    ap.add_argument('--status', action='store_true')
    ap.add_argument('--auto', action='store_true', help='按 TTL 决定是否刷新（需要时下载并覆盖）')
    ap.add_argument('--paths', action='store_true', help='只写路径文件，给流水线用')
    ap.add_argument('--force', action='store_true', help='无视 TTL，强制重新拉一版并覆盖')
    ap.add_argument('--from', dest='from_files', action='append', default=[],
                    metavar='TAG=PATH', help='本地已有的 xlsx（kdocs 导出/浏览器下载）')
    ap.add_argument('--origin', dest='origin_files', action='append', default=[],
                    metavar='TAG=PATH', help='本地已有的原件（WPS .et），抽真原图')
    ap.add_argument('--dl', dest='dl_urls', action='append', default=[],
                    metavar='TAG=URL', help='原件签名下载地址（kdocs download_file）')
    ap.add_argument('--login', action='store_true',
                    help='浏览器通道/原件通道未登录时，开可见窗口扫码（专用 profile，扫一次长期有效）')
    ap.add_argument('--cdp', default='', help='接管已开调试端口的浏览器')
    ap.add_argument('--timeout', type=int, default=900)
    ap.add_argument('--work', default='build')
    ap.add_argument('--no-direct', action='store_true', help='不尝试直连下载（只用手上的文件）')
    ap.add_argument('--no-browser', action='store_true',
                    help='不走浏览器通道（默认直连失败后会复用专用 Chrome profile 的登录态导出）')
    ap.add_argument('--keep-prev', action='store_true',
                    help='保留上一版 prev.xlsx（默认不留，直接覆盖；全年册很大时可省一半磁盘）')
    a = ap.parse_args()

    global CACHE, SNAP, STATE, KEEP_PREV
    KEEP_PREV = bool(a.keep_prev)
    if a.cache_dir:
        CACHE = Path(a.cache_dir).expanduser().resolve()
        SNAP = CACHE / 'snapshots'
        STATE = CACHE / 'state.json'

    cfg, all_items = cfg_items()
    if not all_items:
        print(f'[错误] 没找到源配置：{CONFIG}')
        return 2
    items = dict(all_items)
    if a.tags:
        want = {t.strip().upper() for t in a.tags.split(',') if t.strip()}
        items = {k: v for k, v in all_items.items() if k in want}
        miss = want - set(items)
        if miss:
            print(f'[错误] 源清单里没有这些 tag：{", ".join(sorted(miss))}')
            return 2
    ttl = a.ttl if a.ttl is not None else float((cfg or {}).get('ttl_hours', DEFAULT_TTL))
    tags = list(items)

    for tag in tags:
        migrate_legacy(tag, items[tag])

    from_map = parse_kv(a.from_files, tags)
    origin_map = parse_kv(a.origin_files, tags)
    dl_map = parse_kv(a.dl_urls, tags)

    # 手工落盘（不算 TTL，直接覆盖）
    for tag, p in from_map.items():
        if tag not in items:
            print(f'[错误] --from 里的 tag {tag} 不在源清单')
            return 2
        adopt_xlsx(tag, items[tag], p, 'from-file')
    for tag, p in origin_map.items():
        adopt_origin(tag, items[tag], p, 'from-file')
    for tag, url in dl_map.items():
        pull_origin_via_url(tag, items[tag], url, a.login, a.cdp, a.timeout)

    if a.status or (not a.auto and not a.paths and not (from_map or origin_map or dl_map)):
        write_for_pipeline(items, a.work, ttl)
        print()
        return print_status(items, ttl)

    if a.auto:
        failed = []
        for tag, it in items.items():
            s = state_of(tag, ttl)
            if s['status'] == 'FRESH' and not a.force:
                print(f'[新鲜] {tag} {it.get("name", "")}：{human_age(s["age"])} 的快照'
                      f'（{it.get("cache")}），2 小时内不重复下载')
                continue
            why = '强制刷新' if a.force and s['status'] == 'FRESH' else s['status']
            print(f'\n▶ {tag} {it.get("name", "")}：{why}，开始刷新')
            if tag in from_map or tag in dl_map:
                print('  本次已用手上的文件覆盖过，跳过下载')
                continue
            ok = False
            if not a.no_direct:
                ok, info = pull_direct(tag, it)
                if ok:
                    print(f'  ✓ 直连下载成功（{info}）')
                else:
                    print(f'  × 直连失败：{info}')
            if not ok and not a.no_browser:
                ok, info = pull_kdocs(tag, it, a.login, a.cdp, a.timeout)
                if ok:
                    print(f'  ✓ 浏览器通道成功（{info}）')
                else:
                    print(f'  × 浏览器通道失败：{info}')
            if not ok:
                failed.append(tag)
        if failed:
            print_recipe(failed)
            # 有的能刷、有的刷不到：能用的先给流水线，但退出码仍报 3 让调用方决策
            write_for_pipeline({k: v for k, v in items.items()
                                if state_of(k, ttl)['path']}, a.work, ttl)
            return 3

    write_for_pipeline(items, a.work, ttl)
    return 0


if __name__ == '__main__':
    sys.exit(main())
