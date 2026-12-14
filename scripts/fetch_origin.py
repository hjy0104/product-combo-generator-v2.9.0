# -*- coding: utf-8 -*-
"""取价册**原始件**，并把里面的真原图抽成 `<work>/pics_origin/ID_xxx.png`

为什么值得单独做一条通道（2026-11-16 实测，别再绕路）：
    · kdocs「导出为 xlsx」≈447KB，`xl/media` 空、无 cellimages，图片字节压根没导出；
      在线导图受 WPS 限制（300% 封顶，实测有效像素 100–260px）。
    · 同一份文档的**原件** 159MB，是 WPS `.et` 内核（OLE 复合文档），
      其中 `ETCellImageData` 流本身就是一个 zip：`xl/cellImages.xml` + `xl/media/*`。
      这部分是**真原图**（实测 700–1200px，200–400KB/张），且 6 秒能全抽出来。
    · 另一部分图在文档里是**附件引用**（`r:link` + `?=MSIULTBKABQDK` 这类 token），
      原件里没有字节；附件接口 `/attachment/shapes` 与 MCP `download_attachment`
      给的都是 ~120px 缩略图（登录态也一样，max_edge 参数被忽略）。
      → 这部分只能用在线导图，清晰度天花板就在源文档自身。

所以「原件」买到的是：不需要登录、不占浏览器、全部 26%~100% 的图直接拿到真原图
（比例看这份文档有多少图是内嵌的）。剩下没覆盖的 ID 交给 fetch_pics 在线补。

用法：
    # ① 签名地址（agent 调 kdocs 的 download_file 拿到 url）
    python scripts/fetch_origin.py --tag A --dl "https://ksc-bj.ag.wps.cn/api/object/2_xxx"

    # ② 本机专用 profile 里还没登录：开一个窗口扫码，登录态会留着（之后免登录）
    python scripts/fetch_origin.py --tag A --dl "..." --login

    # ③ 已经手动下好了
    python scripts/fetch_origin.py --tag A --file "D:/下载/春节特刊原件.et"

    # ④ 只看状态
    python scripts/fetch_origin.py --tag A --check

退出码：0 成功 / 2 参数或环境问题 / 3 未登录 / 4 超时 / 5 拿到的不是原件
"""
import argparse
import hashlib
import json
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
except Exception:
    pass

HERE = Path(__file__).resolve().parent
SKILL = HERE.parent
CACHE = Path.home() / '.workbuddy' / 'cache' / 'product-combo-generator'
STATE = CACHE / 'state.json'
CONFIG = SKILL / 'assets' / 'sources.config.json'
sys.path.insert(0, str(HERE))

import et_images as ET  # noqa: E402


# ---------------- 配置 / 状态 ----------------
def load_json(p, default=None):
    try:
        return json.loads(Path(p).read_text(encoding='utf-8'))
    except (OSError, ValueError):
        return default


def cfg_items():
    cfg = load_json(CONFIG, {}) or {}
    out = {}
    for tag, v in (cfg.get('items') or {}).items():
        v = dict(v or {})
        v['tag'] = tag
        out[tag.upper()] = v
    return out


def state():
    st = load_json(STATE, {}) or {}
    st.setdefault('items', {})
    return st


def save_state(st):
    CACHE.mkdir(parents=True, exist_ok=True)
    tmp = STATE.with_suffix('.tmp')
    tmp.write_text(json.dumps(st, ensure_ascii=False, indent=2), encoding='utf-8')
    tmp.replace(STATE)


# ---------------- 体检 ----------------
def inspect(p: Path):
    """→ dict(kind, ok, media, ext_refs, size, err)  kind: et | xlsx | bad"""
    info = {'kind': 'bad', 'ok': False, 'media': 0, 'ext_refs': 0,
            'size': p.stat().st_size if p.exists() else 0, 'err': '',
            'sheets': 0, 'dispimg': 0}
    if not p.exists():
        info['err'] = '文件不存在'
        return info
    try:
        if ET.is_cfb(p):
            info['kind'] = 'et'
            local, ext = ET.pic_map(p)
            info['media'] = len(local)
            info['ext_refs'] = len(ext)
            info['ok'] = bool(local)
            if not local:
                info['err'] = 'OLE 里没有 cellImages 图库'
            return info
        with zipfile.ZipFile(p) as z:
            names = z.namelist()
            if not any(n.startswith('xl/') for n in names):
                info['err'] = '不是 xlsx（缺 xl/）'
                return info
            info['kind'] = 'xlsx'
            info['media'] = sum(1 for n in names
                                if n.startswith('xl/media/') and not n.endswith('/'))
            ci = [n for n in names if n.lower() in ('xl/cellimages.xml',)]
            if ci:
                local, ext = ET.pic_map(p)
                info['media'], info['ext_refs'] = max(info['media'], len(local)), len(ext)
            try:
                import xml.etree.ElementTree as XET
                wb = XET.fromstring(z.read('xl/workbook.xml'))
                info['sheets'] = len(list(wb.iter(
                    '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}sheet')))
            except Exception:
                pass
            for n in names:
                if n.startswith('xl/worksheets/') and n.endswith('.xml'):
                    info['dispimg'] += z.read(n).decode('utf-8', 'ignore').count('DISPIMG(')
            info['ok'] = info['media'] > 0 and bool(ci)
            if not info['ok']:
                info['err'] = '没有 cellimages / xl/media（是 kdocs 导出件，不是原件）'
    except zipfile.BadZipFile:
        info['err'] = '不是有效 zip'
    except OSError as e:
        info['err'] = f'读不了：{e}'
    except ValueError as e:
        info['err'] = str(e)
    return info


def sha1_of(p: Path):
    h = hashlib.sha1()
    with open(p, 'rb') as f:
        for b in iter(lambda: f.read(1 << 20), b''):
            h.update(b)
    return h.hexdigest()


def pool_ids(work: Path):
    """本单真正要用到的 ID（没有产品池就返回 None，表示全抽）"""
    f = work / 'products.jsonl'
    if not f.exists():
        return None
    out = set()
    for line in f.open(encoding='utf-8'):
        try:
            i = str(json.loads(line).get('产品图片') or '').strip()
        except Exception:
            continue
        if i:
            out.add(i)
    return out or None


# ---------------- 主流程 ----------------
def main():
    ap = argparse.ArgumentParser(description='取价册原始件并抽出真原图')
    ap.add_argument('--tag', default='A')
    ap.add_argument('--dl', default='', help='签名下载地址（kdocs download_file 的 url）')
    ap.add_argument('--file', default='', help='已下好的原件')
    ap.add_argument('--out', default='', help='原件落盘路径（默认缓存目录 <cache名>-原件.<ext>）')
    ap.add_argument('--work', default='build', help='工作目录（pics_origin 放这里）')
    ap.add_argument('--pics-dir', default='', help='原图输出目录（默认 <work>/pics_origin）')
    ap.add_argument('--cdp', default='', help='接管已开调试端口的浏览器')
    ap.add_argument('--launch', action='store_true', help='自己拉起无头 Chrome')
    ap.add_argument('--login', action='store_true', help='开可见窗口扫码登录')
    ap.add_argument('--profile', default='', help='Chrome User Data 目录')
    ap.add_argument('--timeout', type=int, default=900)
    ap.add_argument('--check', action='store_true')
    ap.add_argument('--force', action='store_true', help='已有原件也重下/重抽')
    ap.add_argument('--no-mark', action='store_true', help='不写 state.json')
    a = ap.parse_args()

    tag = a.tag.strip().upper()
    it = cfg_items().get(tag)
    if not it:
        print(f'[错误] assets/sources.config.json 里没有 tag={tag}')
        return 2
    export = CACHE / it.get('cache', f'{tag}.xlsx')
    out = Path(a.out).expanduser() if a.out else CACHE / (Path(it.get('cache', tag)).stem + '-原件.et')
    work = Path(a.work)
    pics_dir = Path(a.pics_dir) if a.pics_dir else work / 'pics_origin'

    # ---------- --check ----------
    if a.check:
        st = state()
        ent = (st['items'].get(tag) or {}).get('origin') or {}
        p = Path(ent['path']) if ent.get('path') else out
        print(f'源 {tag} {it.get("name", "")}')
        print(f'  导出件 : {export.name} ' + (f'{export.stat().st_size / 1e6:.1f} MB'
                                             if export.exists() else '(无)'))
        if not p.exists():
            print(f'  原始件 : 无 → python scripts/fetch_origin.py --tag {tag} --dl "<url>"')
        else:
            info = inspect(p)
            print(f'  原始件 : {p.name} {info["size"] / 1e6:.0f} MB（{info["kind"]}）')
            print(f'           内嵌原图 {info["media"]} 张，附件引用 {info["ext_refs"]} 张'
                  f'（附件在源文档里就只有 ~120px）')
        n = len(list(pics_dir.glob('ID_*'))) if pics_dir.exists() else 0
        print(f'  已抽原图: {pics_dir} → {n} 张')
        return 0 if n else 3

    # ---------- 下载 ----------
    if not out.exists() or a.force:
        if a.file:
            src = Path(a.file).expanduser()
            if not src.exists():
                print(f'[错误] 文件不存在：{src}')
                return 2
            if src.resolve() != out.resolve():
                CACHE.mkdir(parents=True, exist_ok=True)
                print(f'复制 {src.name} → {out.name}（{src.stat().st_size / 1e6:.0f} MB）…')
                shutil.copy2(src, out)
        else:
            if not a.dl:
                print('[错误] 缺下载地址：\n'
                      '   ① agent 调 kdocs 的 download_file 工具拿 url，传给 --dl\n'
                      '   ② 或用 --file 指定已下好的原件')
                return 2
            node = shutil.which('node')
            if not node:
                print('[错误] 本机没有 node')
                return 2
            cmd = [node, str(HERE / 'origin_fetch.js'), '--dl', a.dl, '--out', str(out),
                   '--timeout', str(a.timeout)]
            if it.get('url'):
                cmd += ['--share', it['url']]
            for flag in ('launch', 'login'):
                if getattr(a, flag):
                    cmd.append('--' + flag)
            if a.cdp:
                cmd += ['--cdp', a.cdp]
            if a.profile:
                cmd += ['--profile', a.profile]
            print('▶ 下载原件（浏览器通道）…')
            rc = subprocess.run(cmd).returncode
            if rc != 0:
                print(f'\n[下载失败 rc={rc}]')
                if rc == 3:
                    print('  浏览器里没登录金山文档。开窗口扫码一次即可（登录态会留着）：')
                    print(f'  python scripts/fetch_origin.py --tag {tag} --dl "<同一个地址>" --login')
                elif rc == 4:
                    print('  超时：确认能访问 ksc-bj.ag.wps.cn；或手动下载后 --file 指定')
                return rc
    else:
        print(f'[复用] 已有原件 {out.name}（{out.stat().st_size / 1e6:.0f} MB）')

    info = inspect(out)
    if not info['ok']:
        print(f'[错误] 这不是可用的原件：{info["err"]}')
        print('  拿到的可能是「导出/另存为」的文件；原件的特征是 WPS .et 内核或带 xl/media 的 xlsx')
        return 5

    # ---------- 抽原图 ----------
    only = None if a.force else pool_ids(work)
    if only:
        # 池里的图已经抽过就不用再抽（增量）
        have = {p.stem for p in pics_dir.glob('ID_*')} if pics_dir.exists() else set()
        only = {i for i in only if i not in have} or None
    print(f'\n== 抽原图 ==')
    if only is not None and not only:
        print('  池里的图都抽过了，跳过')
        stats = {'ok': 0, 'bytes': 0, 'ext_refs': [], 'kind': info['kind']}
    else:
        stats = ET.extract(out, pics_dir, only)

    # ---------- 覆盖率 ----------
    if only is None:
        need = pool_ids(work)
    else:
        need = only
    got = {p.stem for p in pics_dir.glob('ID_*')}
    if need:
        hit = len(need & got)
        print(f'  覆盖：{hit}/{len(need)} 个本单要用的 ID 已拿到真原图')
        rest = need - got
        if rest:
            print(f'  其余 {len(rest)} 个在原件里是附件引用（源文档自身只有 ~120px），'
                  f'交给 fetch_pics 在线补：')
            print(f'  python scripts/fetch_pics.py --work {work}')

    # ---------- xlsx 原件：顺手合并 images_index ----------
    if info['kind'] == 'xlsx':
        try:
            import extract_pool as EP
            with zipfile.ZipFile(out) as z:
                idx = EP.parse_images_index(z)
            if idx:
                f = work / 'images_index.json'
                cur = load_json(f, {}) or {}
                pre = f'{tag}|'
                cur = {k: v for k, v in cur.items() if not k.startswith(pre)}
                cur.update({f'{tag}|{k}': v for k, v in idx.items()})
                work.mkdir(parents=True, exist_ok=True)
                f.write_text(json.dumps(cur, ensure_ascii=False, indent=1), encoding='utf-8')
                print(f'  已合并 images_index：{f}（{tag} 段 {len(idx)} 条）')
        except Exception as e:
            print(f'  [warn] 合并 images_index 失败：{e}')

    # ---------- 登记 ----------
    if not a.no_mark:
        st = state()
        ent = st['items'].get(tag) or {'tag': tag, 'name': it.get('name', '')}
        ent['origin'] = {
            'path': str(out.resolve()), 'size': info['size'], 'sha1': sha1_of(out),
            'kind': info['kind'], 'media': info['media'], 'ext_refs': info['ext_refs'],
            'pics_dir': str(pics_dir.resolve()),
            'fetched_at': __import__('datetime').datetime.now().astimezone().isoformat(timespec='seconds'),
        }
        st['items'][tag] = ent
        save_state(st)
        print(f'  ✓ 已登记 {tag}.origin（导出件的快照时间未改动，保鲜判定不受影响）')

    print('\n== 下一步 ==')
    print(f'  python scripts/fetch_pics.py --work {work}   # 已抽到的跳过，只在线补剩下的')
    print(f'  python scripts/render_combo.py ... --pics {pics_dir},{work / "pics_clean"},{work / "pics"}')
    return 0


if __name__ == '__main__':
    sys.exit(main())
