# -*- coding: utf-8 -*-
"""在线价册源的「新鲜度」管理：检查 / 登记 / 尝试直连下载 / 解析成本地路径

价册是在线文档（金山文档）实时更新的，本地 xlsx 只是某一时刻的快照。
默认保鲜阈值 TTL = 2 小时：任务开始前先 check，过期就不许拿旧数据跑。

用法：
    # 只看状态（退出码 0=全部新鲜，3=有源过期/缺失）
    python refresh_sources.py --check [--config sources.config.json] [--max-age-hours 2]

    # 把刚取到的新文件登记为「刚刚刷新」（kdocs 连接器 / 浏览器导出 / 用户手动下载后都走这条）
    python refresh_sources.py --mark A --file "D:/下载/春节特刊.xlsx" [--method kdocs]

    # 尝试直连下载公开导出链接（需公开可下载权限；需要登录的直接报错并给出替代方案）
    python refresh_sources.py --download [--cookie "..."]

    # 输出给流水线用的本地路径 + 快照信息
    python refresh_sources.py --resolve --out build

state 文件在 ~/.workbuddy/cache/product-combo-generator/state.json，
跨任务共享：所以「每 2 小时刷新一次」是全局的，同一小时内多次做任务不会重复下载几百 MB。
"""
import argparse
import hashlib
import json
import os
import shutil
import sys
import tempfile
import unicodedata
import urllib.error
import urllib.request
from datetime import datetime, timedelta, timezone
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
except Exception:
    pass

HERE = Path(__file__).resolve().parent
SKILL = HERE.parent
CACHE_DIR = Path.home() / '.workbuddy' / 'cache' / 'product-combo-generator'
STATE_FILE = CACHE_DIR / 'state.json'
DEFAULT_CONFIG = SKILL / 'assets' / 'sources.config.json'
DEFAULT_TTL = 2.0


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


def load_state():
    st = load_json(STATE_FILE, None) or {}
    st.setdefault('items', {})
    st.setdefault('version', 1)
    return st


def save_state(st):
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    tmp = STATE_FILE.with_suffix('.tmp')
    tmp.write_text(json.dumps(st, ensure_ascii=False, indent=2), encoding='utf-8')
    tmp.replace(STATE_FILE)


def load_config(path):
    p = Path(path) if path else (DEFAULT_CONFIG if DEFAULT_CONFIG.exists() else None)
    if not p or not Path(p).exists():
        return None, None
    cfg = load_json(p, None)
    if not cfg:
        print(f'[错误] 配置文件无法解析：{p}')
        sys.exit(2)
    items = []
    raw = cfg.get('items') or {}
    if isinstance(raw, dict):
        for tag, v in raw.items():
            v = dict(v or {})
            v.setdefault('tag', tag)
            items.append(v)
    else:
        for v in raw:
            items.append(dict(v))
    for it in items:
        it.setdefault('tag', '?')
        it.setdefault('name', it['tag'])
        it.setdefault('cache', f"{it['tag']}.xlsx")
        it.setdefault('required', True)
    return cfg, items


def find_item(items, tag):
    for it in items:
        if str(it['tag']).upper() == str(tag).upper():
            return it
    return None


# ---------------- 状态判定 ----------------
def resolve_item(it, state):
    """-> (path|None, meta dict)  meta: fetched_at/age_hours/method/url"""
    tag = it['tag']
    entry = state['items'].get(tag) or {}
    # 1) 已登记且文件还在
    p = entry.get('path')
    if p and Path(p).exists():
        ts = parse_iso(entry.get('fetched_at')) or datetime.fromtimestamp(
            Path(p).stat().st_mtime).astimezone()
        return Path(p), {'fetched_at': iso(ts), 'method': entry.get('method', 'cache'),
                         'url': entry.get('url') or it.get('url', ''),
                         'sha1': entry.get('sha1', ''),
                         'times_fetched': entry.get('times_fetched', 0)}
    # 2) 缓存目录里已有同名文件（无登记，按 mtime 认）
    cache = CACHE_DIR / it['cache']
    if cache.exists():
        ts = datetime.fromtimestamp(cache.stat().st_mtime).astimezone()
        return cache, {'fetched_at': iso(ts), 'method': 'cache-file',
                       'url': it.get('url', ''), 'sha1': '', 'times_fetched': 0}
    # 3) 配置里写死的本地兜底路径
    local = it.get('local')
    if local and Path(local).exists():
        ts = datetime.fromtimestamp(Path(local).stat().st_mtime).astimezone()
        return Path(local), {'fetched_at': iso(ts), 'method': 'local-file',
                             'url': it.get('url', ''), 'sha1': '', 'times_fetched': 0}
    return None, {'fetched_at': None, 'method': 'missing', 'url': it.get('url', ''),
                  'sha1': '', 'times_fetched': 0}


def inspect(items, state, ttl):
    rows = []
    for it in items:
        path, meta = resolve_item(it, state)
        ts = parse_iso(meta['fetched_at'])
        age = (now() - ts).total_seconds() / 3600 if ts else None
        if path is None:
            status = 'MISSING'
        elif age is not None and age > ttl:
            status = 'STALE'
        else:
            status = 'FRESH'
        rows.append({'tag': it['tag'], 'name': it['name'], 'path': str(path) if path else '',
                     'status': status, 'age_hours': None if age is None else round(age, 2),
                     'ttl_hours': ttl, 'fetched_at': meta['fetched_at'],
                     'method': meta['method'], 'url': meta['url'],
                     'required': bool(it.get('required', True))})
    return rows


def dwidth(s):
    """终端显示宽度（中文/全角算 2 格）"""
    w = 0
    for ch in str(s):
        w += 2 if unicodedata.east_asian_width(ch) in ('W', 'F', 'A') else 1
    return w


def pad(s, width):
    s = str(s)
    return s + ' ' * max(0, width - dwidth(s))


def print_rows(rows):
    print(pad('源', 4) + pad('状态', 10) + pad('快照时间', 27) + pad('距今', 14)
          + pad('方式', 16) + '文件')
    for r in rows:
        print(pad(r['tag'], 4) + pad(r['status'], 10) + pad(r['fetched_at'] or '-', 27)
              + pad(human_age(r['age_hours']), 14) + pad(r['method'], 16)
              + (r['path'] or '-'))
    bad = [r for r in rows if r['status'] != 'FRESH' and r['required']]
    if bad:
        print(f"\n[需要刷新] {', '.join(r['tag'] for r in bad)}"
              f"（保鲜阈值 {rows[0]['ttl_hours']} 小时）")


# ---------------- 下载 ----------------
def is_xlsx(path):
    try:
        with open(path, 'rb') as f:
            if f.read(4) != b'PK\x03\x04':
                return False
        import zipfile
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
        return any(n.startswith('xl/') for n in names)
    except Exception:
        return False


def sniff_html(path, limit=4000):
    try:
        head = Path(path).read_bytes()[:limit].lower()
    except OSError:
        return False
    return b'<html' in head or b'<!doctype html' in head


def try_download(url, dest, cookie=''):
    """直连下载。成功返回 (True, method)；失败返回 (False, 原因)。"""
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 '
                      '(KHTML, like Gecko) Chrome/124.0 Safari/537.36',
        'Accept': 'application/octet-stream,application/vnd.openxmlformats-officedocument.'
                  'spreadsheetml.sheet,*/*',
        'Referer': url,
    }
    if cookie:
        headers['Cookie'] = cookie
    dest.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(suffix='.part', dir=str(dest.parent))
    os.close(fd)
    try:
        req = urllib.request.Request(url, headers=headers)
        with urllib.request.urlopen(req, timeout=60) as r:
            ctype = (r.headers.get('Content-Type') or '').lower()
            total = r.headers.get('Content-Length')
            with open(tmp, 'wb') as f:
                done = 0
                while True:
                    chunk = r.read(1 << 20)
                    if not chunk:
                        break
                    f.write(chunk)
                    done += len(chunk)
                    if total and int(total) > 0 and done % (64 << 20) < (1 << 20):
                        print(f'    ... {done / 1048576:.0f}/{int(total) / 1048576:.0f} MB')
        if sniff_html(tmp):
            return False, '链接返回的是网页（需要登录或无公开下载权限）'
        if not is_xlsx(tmp):
            return False, '下载内容不是有效的 xlsx（可能是登录页/错误页/受保护文件）'
        Path(tmp).replace(dest)
        return True, 'direct-download'
    except urllib.error.HTTPError as e:
        return False, f'HTTP {e.code}（多半需要登录态）'
    except Exception as e:
        return False, f'{type(e).__name__}: {e}'
    finally:
        if Path(tmp).exists():
            Path(tmp).unlink(missing_ok=True)


# ---------------- 命令 ----------------
def cmd_check(items, state, ttl, as_json):
    rows = inspect(items, state, ttl)
    if as_json:
        print(json.dumps({'checked_at': iso(now()), 'ttl_hours': ttl, 'items': rows},
                         ensure_ascii=False))
    else:
        print_rows(rows)
    return 0 if all(r['status'] == 'FRESH' for r in rows if r['required']) else 3


def cmd_mark(items, state, tag, path, method):
    it = find_item(items, tag)
    if not it:
        print(f'[错误] 配置里没有 tag={tag} 的源')
        return 2
    src = Path(path).expanduser()
    if not src.exists():
        print(f'[错误] 文件不存在：{src}')
        return 2
    if not is_xlsx(src):
        print(f'[错误] 不是有效的 xlsx：{src}')
        return 2
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    dst = CACHE_DIR / it['cache']
    if src.resolve() != dst.resolve():
        shutil.copy2(src, dst)
    sha1 = hashlib.sha1()
    with open(dst, 'rb') as f:
        for b in iter(lambda: f.read(1 << 20), b''):
            sha1.update(b)
    prev = state['items'].get(tag) or {}
    same = bool(prev.get('sha1')) and prev['sha1'] == sha1.hexdigest()
    state['items'][tag] = {
        'tag': tag, 'name': it['name'], 'path': str(dst), 'url': it.get('url', ''),
        'fetched_at': iso(now()), 'method': method or 'manual',
        'size': dst.stat().st_size, 'sha1': sha1.hexdigest(),
        'times_fetched': int(prev.get('times_fetched', 0)) + 1,
    }
    # 原件（.et）登记与真原图目录必须留着：早先整条覆盖会把它抹掉，
    # 结果下个任务找不到 pics_origin，图片又退回 100–260px 的在线缩略图。
    if prev.get('origin'):
        state['items'][tag]['origin'] = prev['origin']
    save_state(state)
    print(f'[已登记] {tag} {it["name"]} → {dst} '
          f'({dst.stat().st_size / 1048576:.0f} MB，累计刷新 {state["items"][tag]["times_fetched"]} 次)')
    if prev.get('sha1'):
        print('  内容与上次' + ('一致（线上未变化）' if same else '不同（线上确有更新，旧方案不可复用）'))
    return 0


def cmd_download(items, state, ttl, cookie):
    rows = inspect(items, state, ttl)
    todo = [r for r in rows if r['status'] != 'FRESH']
    if not todo:
        print('[跳过] 所有源都在保鲜期内，无需下载')
        return 0
    bad = []
    for r in todo:
        it = find_item(items, r['tag'])
        url = (it.get('url') or '').strip()
        print(f"\n▶ {r['tag']} {r['name']}  {r['status']}")
        if not url.lower().startswith('http'):
            bad.append((r['tag'], '配置里没有 http(s) 链接'))
            print('    × 配置里没有可下载的链接')
            continue
        dst = CACHE_DIR / it['cache']
        print(f'  尝试直连：{url}')
        ok, info = try_download(url, dst, cookie)
        if ok:
            cmd_mark(items, state, r['tag'], dst, info)
        else:
            print(f'   × {info}')
            bad.append((r['tag'], info))
    if bad:
        print('\n[未能自动刷新]')
        for tag, why in bad:
            print(f'  {tag}: {why}')
        print('\n改用这两条路之一（拿到文件后登记即可）：')
        print('  ① 金山文档连接器：用 kdocs 能力把该文档导出 xlsx 到本地，再 --mark')
        print('  ② 浏览器/手动：打开文档 → 右上「…」→ 下载为 Excel(.xlsx)，再 --mark')
        print('  python refresh_sources.py --mark <TAG> --file "<下载到的xlsx>" --method kdocs')
        return 3
    return 0


def cmd_resolve(items, state, ttl, out):
    rows = inspect(items, state, ttl)
    out = Path(out).resolve()
    out.mkdir(parents=True, exist_ok=True)
    paths = {r['tag']: r['path'] for r in rows if r['path']}
    missing = [r['tag'] for r in rows if not r['path'] and r['required']]
    if missing:
        print(f'[错误] 这些源没有可用本地文件：{", ".join(missing)}')
        return 3
    (out / 'source_paths.json').write_text(
        json.dumps(paths, ensure_ascii=False, indent=2), encoding='utf-8')
    snap = {'checked_at': iso(now()), 'ttl_hours': ttl, 'items': rows}
    (out / 'sources_snapshot.json').write_text(
        json.dumps(snap, ensure_ascii=False, indent=2), encoding='utf-8')
    print('[路径] ' + '  '.join(f'{k}={v}' for k, v in paths.items()))
    oldest = max((r for r in rows if r['age_hours'] is not None),
                 key=lambda r: r['age_hours'], default=None)
    if oldest:
        print(f"[快照] 最旧 {oldest['tag']} {human_age(oldest['age_hours'])}；"
              f"保鲜阈值 {ttl} 小时")
    return 0


def main():
    ap = argparse.ArgumentParser(description='在线价册源新鲜度管理（默认 2 小时 TTL）')
    ap.add_argument('--config', default='')
    ap.add_argument('--max-age-hours', type=float, default=None)
    ap.add_argument('--cache-dir', default='')
    ap.add_argument('--check', action='store_true')
    ap.add_argument('--json', action='store_true')
    ap.add_argument('--mark', default='', metavar='TAG')
    ap.add_argument('--file', default='')
    ap.add_argument('--method', default='manual')
    ap.add_argument('--download', action='store_true')
    ap.add_argument('--cookie', default='')
    ap.add_argument('--tags', default='',
                    help='只处理这些源（逗号分隔，如 "A" 或 "A,B"）；不写=全部')
    ap.add_argument('--resolve', action='store_true')
    ap.add_argument('--out', default='build')
    args = ap.parse_args()

    global CACHE_DIR, STATE_FILE
    if args.cache_dir:
        CACHE_DIR = Path(args.cache_dir).expanduser().resolve()
        STATE_FILE = CACHE_DIR / 'state.json'

    cfg, items = load_config(args.config)
    if not items:
        print(f'[错误] 没找到源配置：{args.config or DEFAULT_CONFIG}')
        return 2
    if args.tags:
        want = {t.strip().upper() for t in args.tags.split(',') if t.strip()}
        picked = [it for it in items if str(it['tag']).upper() in want]
        unknown = want - {str(it['tag']).upper() for it in picked}
        if unknown:
            print(f'[错误] 源清单里没有这些 tag：{", ".join(sorted(unknown))}')
            return 2
        items = picked
    ttl = args.max_age_hours if args.max_age_hours is not None else float(
        (cfg or {}).get('ttl_hours', DEFAULT_TTL))
    state = load_state()

    if args.mark:
        if not args.file:
            print('[错误] --mark 需要同时给 --file')
            return 2
        return cmd_mark(items, state, args.mark, args.file, args.method)
    if args.download:
        return cmd_download(items, state, ttl, args.cookie)
    if args.resolve:
        return cmd_resolve(items, state, ttl, args.out)
    return cmd_check(items, state, ttl, args.json)


if __name__ == '__main__':
    sys.exit(main())
