# -*- coding: utf-8 -*-
"""一条命令跑完整条组合方案流水线：新鲜度闸门 → 提取 → 枚举 → 渲染 → 质检 → 交付

用法：
    python run_pipeline.py --rules rules.json [--work build] [--deliver-dir 输出目录] \
        [--skip-extract] [--name 输出文件名(不含扩展名)] \
        [--sources-config 在线源清单] [--max-age-hours 2] [--allow-stale]

两道闸门，任一不过就中止、不产出交付文件：
  1) 数据源新鲜度：价册是在线实时更新的，默认超过 2 小时就必须先刷新（退出码 3）
  2) 交付前质检：逐格核对 / 图片-品名对齐不通过即停止
--allow-stale 只在用户明确同意用旧数据时才加，交付表里会印过期警示。
"""
import argparse
import json
import shutil
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
DEFAULT_TTL = 2.0


def run(script, *args, allow_fail=False):
    import time as _time
    cmd = [sys.executable, str(HERE / script)] + [str(a) for a in args]
    _t0 = _time.monotonic()
    print(f'\n▶ [{_time.strftime("%H:%M:%S")}] 开始 {script}', flush=True)
    r = subprocess.run(cmd)
    _secs = _time.monotonic() - _t0
    print(f'  ✓ [{_time.strftime("%H:%M:%S")}] 完成 {script} 耗时 {_secs:.1f}s 退出码 {r.returncode}', flush=True)
    if r.returncode != 0 and not allow_fail:
        print(f'[中止] {script} 退出码 {r.returncode}')
        sys.exit(r.returncode)
    return r.returncode


def find_source_config(args_cfg, rules, work):
    """源清单优先级：--sources-config > rules.sources_config > work/sources.config.json > 技能自带默认

    2026-11-18 起默认就取技能自带的 sources.config.json：价册一律走本地快照，
    rules.sources 里的本地路径只在对不上清单时才当兜底（或用 rules.local_sources=true 显式指定）。
    """
    if rules.get('local_sources'):
        return None
    for p in (args_cfg, rules.get('sources_config'),
              str(work / 'sources.config.json')):
        if p and Path(str(p)).expanduser().exists():
            return Path(str(p)).expanduser().resolve()
    default = HERE.parent / 'assets' / 'sources.config.json'
    if default.exists():
        return default.resolve()
    return None


def local_snapshot(srcs, ttl, work, allow_stale):
    """无在线清单时：用本地文件 mtime 当快照时间，超过 TTL 也要提醒/拦截"""
    from datetime import datetime, timedelta
    items, stale = {}, []
    for tag, p in srcs.items():
        p = Path(str(p)).expanduser()
        if not p.exists():
            print(f'[中止] 源文件不存在：{tag} → {p}')
            sys.exit(2)
        ts = datetime.fromtimestamp(p.stat().st_mtime).astimezone()
        age = (datetime.now().astimezone() - ts).total_seconds() / 3600
        items[tag] = {'tag': tag, 'path': str(p), 'fetched_at': ts.isoformat(timespec='seconds'),
                      'age_hours': round(age, 2), 'ttl_hours': ttl, 'method': 'local-file',
                      'status': 'STALE' if age > ttl else 'FRESH'}
        if age > ttl:
            stale.append((tag, age))
    snap = {'checked_at': datetime.now().astimezone().isoformat(timespec='seconds'),
            'ttl_hours': ttl, 'items': list(items.values()), 'online': False}
    (work / 'sources_snapshot.json').write_text(
        json.dumps(snap, ensure_ascii=False, indent=2), encoding='utf-8')
    if stale and not allow_stale:
        print(f'\n[中止] 本地价册副本已超过 {ttl} 小时，线上可能已更新：')
        for tag, age in stale:
            print(f'  {tag}: {age:.1f} 小时前的文件（{items[tag]["path"]}）')
        print('请重新从在线文档导出 xlsx 后，用 refresh_sources.py --mark 登记，再重跑。')
        print('若用户明确同意用旧数据，再加 --allow-stale 重跑。')
        sys.exit(3)
    if stale:
        print(f'[警告] 用户已同意使用过期副本：{", ".join(t for t, _ in stale)}')
    return srcs


def prepare_sources(args, rules, work, ttl):
    """第 0 步：本地快照闸门 + 解析本地路径。返回 {tag: path}

    2026-11-18 起改为「本地快照镜像」：每 2 小时把在线价册拉一版 xlsx 落到
    ~/.workbuddy/cache/product-combo-generator/snapshots/<TAG>/current.xlsx，
    下次刷新直接覆盖；任务期间只读本地文件，不再每单现拉现扒。
    """
    cfg = find_source_config(args.sources_config, rules, work)
    if not cfg:
        return local_snapshot(rules.get('sources') or {}, ttl, work, args.allow_stale)

    used = [t for t in (rules.get('sources') or {})]
    tag_args = ['--tags', ','.join(used)] if used else []

    # ① 快照模式（首选）
    sync = HERE / 'sync_snapshot.py'
    if sync.exists() and not args.no_snapshot:
        print(f'[数据源] 本地快照模式（每 2 小时覆盖一版）｜manifest={cfg}｜阈值 {ttl} 小时')
        rc = run('sync_snapshot.py', '--auto', '--work', work, '--config', cfg,
                 '--ttl', ttl, *tag_args, *(['--force'] if args.refresh_snapshot else []),
                 allow_fail=True)
        if rc == 0:
            return json.loads((work / 'source_paths.json').read_text(encoding='utf-8'))
        if rc == 3 and args.allow_stale:
            print('[警告] 快照过期且没拿到新文件，按用户要求继续用现有快照')
            return json.loads((work / 'source_paths.json').read_text(encoding='utf-8'))
        if rc == 3:
            print('\n[中止] 本地快照过期且拿不到新的在线文档，不能拿旧数据出方案。')
            print('先刷新一版（都会就地覆盖旧快照，按顺序试）：')
            print(f'  python {HERE / "sync_snapshot.py"} --auto --work {work} --force --login'
                  f'   # 浏览器通道（推荐，扫一次码长期有效）')
            print(f'  python {HERE / "sync_snapshot.py"} --from A="<导出的xlsx>" --work {work}'
                  f'   # 手上已经有文件时')
            print('若用户明确同意用旧数据，加 --allow-stale 重跑。')
            sys.exit(3)
        print('[提示] 快照脚本不可用，退回旧的刷新流程')

    # ② 旧流程（快照脚本缺失时的兜底）
    print(f'[数据源] 清单：{cfg}（保鲜阈值 {ttl} 小时）')
    rc = run('refresh_sources.py', '--check', '--config', cfg,
             '--max-age-hours', ttl, *tag_args, allow_fail=True)
    if rc == 3:
        if not args.allow_stale:
            print('\n[中止] 在线价册源已超过保鲜阈值，不能拿旧数据出方案。先刷新：')
            print(f'  python {HERE / "refresh_sources.py"} --download --config "{cfg}"')
            print('  # 直连下载失败（金山文档需登录）时：用 kdocs 能力或浏览器导出 xlsx，然后')
            print(f'  python {HERE / "refresh_sources.py"} --mark <TAG> --file "<xlsx>" --method kdocs')
            print('刷新后再重跑本命令。若用户明确同意用旧数据，加 --allow-stale。')
            sys.exit(3)
        print('[警告] 用户已同意跳过新鲜度校验，继续使用旧快照')
    rc = run('refresh_sources.py', '--resolve', '--out', work, '--config', cfg,
             '--max-age-hours', ttl, *tag_args, allow_fail=True)
    if rc != 0:
        print('[中止] 源路径解析失败，见上')
        sys.exit(rc)
    return json.loads((work / 'source_paths.json').read_text(encoding='utf-8'))


def pic_dirs_for(work):
    """图片目录：快照缓存（原件原图优先）→ 工作目录里的导图

    pic_dirs.json 由 sync_snapshot.py 写出；缓存目录跨任务复用，
    所以换个 build 目录也不会退回 100–260px 的缩略图。
    """
    work = Path(work)
    origin, online = [], []
    pj = work / 'pic_dirs.json'
    if pj.exists():
        try:
            d = json.loads(pj.read_text(encoding='utf-8'))
            origin = [p for p in (d.get('origin') or []) if p and Path(p).exists()]
            online = [p for p in (d.get('online') or []) if p and Path(p).exists()]
        except Exception:
            pass
    dirs = origin + [str(work / 'pics_origin')] + online + [str(work / 'pics_clean'),
                                                            str(work / 'pics')]
    return ','.join(dict.fromkeys(dirs))


def check_pool_basis(pool, snapshot, allow_stale):
    """--skip-extract 时：产品池必须建立在当前快照之上，否则等于用旧价册出方案"""
    from datetime import datetime
    if not snapshot.exists():
        return
    snap = json.loads(snapshot.read_text(encoding='utf-8'))
    newest, tags = None, []
    for it in snap.get('items') or []:
        try:
            d = datetime.fromisoformat(str(it.get('fetched_at')))
        except (TypeError, ValueError):
            continue
        if d.tzinfo is None:
            d = d.astimezone()
        if newest is None or d > newest:
            newest, tags = d, [it.get('tag')]
        elif d == newest:
            tags.append(it.get('tag'))
    if newest is None:
        return
    pool_ts = datetime.fromtimestamp(pool.stat().st_mtime).astimezone()
    if newest <= pool_ts:
        return
    msg = (f'产品池生成于 {pool_ts:%m-%d %H:%M}，但 {" / ".join(t for t in tags if t)} '
           f'的快照更新于 {newest:%m-%d %H:%M} —— 池子基于旧价册。')
    if not allow_stale:
        print(f'\n[中止] {msg}')
        print('去掉 --skip-extract 重新提取（多花几分钟，但数据对得上）。')
        print('若用户明确同意用旧池，再加 --allow-stale。')
        sys.exit(3)
    print(f'[警告] {msg}（用户已同意）')


def check_pool_vs_real_snapshot(pool, sources):
    """二次防呆（2026-12-03 图错位事故）：work/sources_snapshot.json 可能是旧副本，
    记录的 fetched_at 骗过 check_pool_basis。真实快照 xlsx 的 mtime 比池新就一律中止，
    与 --allow-stale 无关（图片按行号/映射取字节，旧池+新快照必然图错位）。"""
    import time
    for tag, p in (sources or {}).items():
        fp = Path(str(p))
        if fp.exists() and fp.stat().st_mtime > pool.stat().st_mtime + 60:
            print(f'\n[中止] {tag} 快照文件（{time.strftime("%m-%d %H:%M", time.localtime(fp.stat().st_mtime))}）'
                  f'比产品池（{time.strftime("%m-%d %H:%M", time.localtime(pool.stat().st_mtime))}）新，'
                  '旧池的图片映射对不上这份快照，强行出方案图必错位。')
            print('去掉 --skip-extract 重新提取。')
            sys.exit(3)


def check_images_index_vs_snapshot(images, sources):
    """三次防呆（2026-12-12 静默错图事故）：索引里 TAG|ID→media 编号对不上重导后的快照时，
    渲染会把别家产品的图贴进单元格（不抛错、QC 自证循环也全绿）。渲染层已加真图交叉校验
    会自动回退本地原图，这里再在入口比对索引与当前快照，明确告警让操作者知道索引该重抽。
    只读告警、不改文件（尊重 --skip-extract 复用旧池的语义；渲染层保证出图正确）。"""
    import zipfile
    if not images.exists() or not (sources or {}):
        return
    try:
        sys.path.insert(0, str(HERE))
        from extract_pool import parse_images_index
        disk = json.loads(images.read_text(encoding='utf-8'))
    except Exception:
        return
    mismatch = 0
    checked = 0
    for tag, p in sources.items():
        fp = Path(str(p))
        if not fp.exists():
            continue
        try:
            z = zipfile.ZipFile(fp)
            fresh = parse_images_index(z)   # ID_xxx -> xl/media/imageN.png（当前快照真值）
            z.close()
        except Exception:
            continue
        for iid, media in fresh.items():
            key = f'{tag[:1]}|{iid}'
            if key in disk:
                checked += 1
                if disk[key] != media:
                    mismatch += 1
    if mismatch:
        print(f'\n[警告] images_index.json 与当前快照错位：比对 {checked} 条，{mismatch} 条 media 编号不符。'
              '快照重导后旧索引会把别家产品的图贴进表格（静默错图）。'
              '渲染层会用本地原图交叉校验并自动回退真图，QC 也会拦截，但强烈建议去掉 --skip-extract '
              '重新提取以刷新索引（或按 SKILL.md 用当前快照重抽 images_index.json）。')


def looks_multi(rules):
    """口径 50：判定本单是否「多档 / 多场景」——场景 ≥2 或 档位 ≥2 任一成立即是

    返回 (bool, 一句说明)。单场景单档仍是口径 44 的「建议级」，不强制预估。
    """
    cat = rules.get('category') or {}
    scs = cat.get('scenarios') or []
    if not scs:
        return False, '单场景单档（无 scenarios）'
    n = len(scs)
    tiers = {str(s.get('tier')).strip() for s in scs
             if str(s.get('tier') or '').strip()}
    if n >= 2:
        return True, f'{n} 个场景'
    if len(tiers) >= 2:
        return True, '%d 个档位（%s）' % (len(tiers), '、'.join(sorted(tiers)))
    return False, '单场景单档'


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--rules', required=True)
    ap.add_argument('--work', default='build')
    ap.add_argument('--deliver-dir', default='')
    ap.add_argument('--skip-extract', action='store_true')
    ap.add_argument('--name', default='')
    ap.add_argument('--sources-config', default='',
                    help='在线源清单（默认取 rules.sources_config / work/sources.config.json）')
    ap.add_argument('--max-age-hours', type=float, default=None,
                    help='数据源保鲜阈值，默认 2 小时')
    ap.add_argument('--allow-stale', action='store_true',
                    help='用户明确同意后才可用：跳过新鲜度拦截')
    ap.add_argument('--no-pics', action='store_true',
                    help='跳过图片抓取阶段（交付表将没有产品图，QC 会按 require_image 判失败）')
    ap.add_argument('--allow-missing-pics', action='store_true',
                    help='图片抓不齐也继续（默认缺图即中止，避免交出一张半空表）')
    ap.add_argument('--force-pics', action='store_true',
                    help='本地已有图也全部重抓')
    ap.add_argument('--pics-url', default='',
                    help='在线价册分享链接（默认读 assets/sources.config.json）')
    ap.add_argument('--pics-cdp', default='',
                    help='接已登录浏览器取原图：端口或 ws 地址（可选）')
    ap.add_argument('--origin-dl', default='',
                    help='原件签名下载地址（kdocs download_file 的 url）：先抽真原图(700–1200px)，剩下的才在线导图')
    ap.add_argument('--origin-login', action='store_true',
                    help='取原件时如果没登录，开可见窗口扫码（登录态存专用 profile）')
    ap.add_argument('--no-origin', action='store_true', help='只用在线导图，不碰原件')
    ap.add_argument('--no-snapshot', action='store_true',
                    help='不走本地快照（退回旧的 refresh_sources 流程，调试用）')
    ap.add_argument('--refresh-snapshot', action='store_true',
                    help='无视 2 小时 TTL，强制拉一版新快照并覆盖旧文件')
    ap.add_argument('--fixed-sets', action='store_true',
                    help='本次强制追加春节固定套（周黑鸭常温/特诺娜/纽仕兰牛奶），不看任务是否春节主题')
    ap.add_argument('--no-fixed-sets', action='store_true',
                    help='本次不追加春节固定套')
    ap.add_argument('--no-always-sets', action='store_true',
                    help='本次不追加常驻固定套（上海品牌套）；默认每次都出')
    ap.add_argument('--no-brand-sets', action='store_true',
                    help='本次不追加品牌锚点固定套（紫燕/科尔沁/袋鼠先生）')
    ap.add_argument('--brand-sets', action='store_true',
                    help='本次强制追加品牌锚点固定套（默认按主题自动二选一）')
    ap.add_argument('--no-scene-cluster', action='store_true',
                    help='本次不做场景簇约束（「一个方案一个场景」是最高优先级规则，'
                         '只有用户明确要求允许一套混场景时才用）')
    ap.add_argument('--no-date-prefer', dest='date_prefer', action='store_false',
                    help='本次关闭档期品牌优先（12-01~02-28 默认开启：优先出含'
                         '周黑鸭/特诺娜/袋鼠先生/指定纽仕兰 3.6g 牛奶的方案）')
    ap.add_argument('--date-prefer', dest='date_prefer', action='store_true',
                    help='本次强制开启档期品牌优先（默认按日期自动判定）')
    ap.set_defaults(date_prefer=None)
    ap.add_argument('--skip-gen', action='store_true',
                    help='跳过枚举，直接使用 work/combos.json（用于人工精准微调已交付方案）')
    ap.add_argument('--catalog', default='',
                    help='主选品目录 JSON；默认使用技能 assets/catalog/pool_catalog.json')
    ap.add_argument('--no-catalog', action='store_true',
                    help='本次显式回退全量产品池（默认已正式启用主选品目录）')
    ap.add_argument('--no-catalog-refresh', action='store_true',
                    help='调试用：不按当前价册刷新会话目录，直接用基准目录（价册更新后可能错配）')
    ap.add_argument('--update-baseline', action='store_true',
                    help='质检通过后，把本次按新价册刷新出的会话目录写回基准目录（自动留 .bak 备份）')
    ap.add_argument('--slot-cond-normalize', dest='slot_cond_normalize', action='store_true', default=None,
                    help='本次开启品类条件防呆自动纠正（默认已开，显式指定仅用于覆盖）')
    ap.add_argument('--no-slot-cond-normalize', dest='slot_cond_normalize', action='store_false',
                    help='本次关闭品类条件防呆自动纠正（不推荐）')
    ap.add_argument('--dead-slot-guard', default='', choices=['', 'abort', 'warn', 'off'],
                    help='品类条件死条件闸门：abort(默认,退出码6)/warn/off；覆盖 rules.other.dead_slot_guard')
    ap.add_argument('--no-fixed-preflight', action='store_true',
                    help='跳过固定套预算前置预检（默认已开：枚举后发现固定套「锚点有货但预算装不下」'
                         '即在渲染前中止并给三选一修复路径，退出码 7）')
    ap.add_argument('--estimate-gate', dest='estimate_gate', action='store_true', default=None,
                    help='本次强制开启正式跑前预估闸门（口径 50，多档/多场景默认已开）')
    ap.add_argument('--no-estimate-gate', dest='estimate_gate', action='store_false',
                    help='关闭预估闸门（须用户拍板；汇报必须披露「本版未做正式跑前预估」，退出码 8 对应闸门未过）')
    ap.add_argument('--engine', default='', choices=['', 'dfs', 'cpsat'],
                    help='组合枚举引擎：留空=按 rules.other.engine（缺省 dfs）；cpsat=OR-Tools（配 cpsat_max_solutions/cpsat_max_time/cpsat_mode）。'
                         '2026-12-16 起流水线透传到 gen_combo，修复「rules 写了 engine 但 CLI 顶层覆盖」的历史遗漏')
    args = ap.parse_args()

    rules_path = Path(args.rules).resolve()
    rules = json.loads(rules_path.read_text(encoding='utf-8'))
    work = Path(args.work).resolve()
    work.mkdir(parents=True, exist_ok=True)
    out_dir = work / 'output'
    out_dir.mkdir(exist_ok=True)

    ttl = args.max_age_hours if args.max_age_hours is not None else float(
        rules.get('source_ttl_hours') or DEFAULT_TTL)

    pool = work / 'products.jsonl'
    images = work / 'images_index.json'
    sources = work / 'sources.json'
    combos = work / 'combos.json'
    qc = work / 'qc.json'
    snapshot = work / 'sources_snapshot.json'

    # 0) 数据源新鲜度（每 2 小时必须刷新在线文档；--skip-extract 也要校验）
    srcs = prepare_sources(args, rules, work, ttl)

    # 1) 提取
    if not args.skip_extract:
        if not srcs:
            print('[提示] 数据源为空且未指定 --skip-extract，跳过提取')
        else:
            cmd = ['--out', work]
            for tag, path in srcs.items():
                cmd += ['--src', f'{tag}={path}']
            if rules.get('rating'):
                cmd += ['--rating', rules['rating']]
            run('extract_pool.py', *cmd)
    else:
        for f in (pool, images, sources):
            if not f.exists():
                print(f'[中止] --skip-extract 但缺少 {f}')
                sys.exit(2)
        check_pool_basis(pool, snapshot, args.allow_stale)
        check_pool_vs_real_snapshot(pool, srcs)
        check_images_index_vs_snapshot(images, srcs)
        if not snapshot.exists():
            local_snapshot(rules.get('sources') or {}, ttl, work, True)

    # 1.5) 主选品目录（2026-12-05 起默认启用）：原 products.jsonl 保留全量，
    # 后续枚举、渲染、质检只读活跃池；分类/场景标签/性质族由目录注入。
    catalog = None
    baseline_catalog = None
    refresh_report = None
    if not args.no_catalog:
        import catalog_runtime
        try:
            baseline_catalog = catalog_runtime.resolve_catalog(args.catalog, rules)
        except FileNotFoundError as exc:
            print(f'[中止] {exc}')
            sys.exit(2)
        catalog = baseline_catalog
    if catalog:
        full_pool = pool
        # 1.5a) 价册是在线实时更新的：每次都按当前产品池重建「会话目录」，
        # 人工状态/分类只按 sku_key（品牌+品名+规格+内配）继承，绝不按 P#### 序号。
        if not args.no_catalog_refresh:
            session_catalog = work / 'catalog_current.json'
            refresh_report_path = work / 'catalog_refresh.json'
            print(f'[主选品目录] 基准：{baseline_catalog}')
            run('pool_catalog.py', 'refresh', '--pool', full_pool,
                '--base-catalog', baseline_catalog, '--out', session_catalog,
                '--report', refresh_report_path)
            catalog = session_catalog
            refresh_report = json.loads(refresh_report_path.read_text(encoding='utf-8'))
            bridge = refresh_report.get('bridge') or {}
            if refresh_report.get('online_document_modified'):
                print('[提示] 在线价册相对基准目录有变更：新商品 %s｜身份变更 %s｜一对多歧义 %s；'
                      '新商品与身份变更已自动轻量分类后直接放行（2026-12-11 全量开放口径），'
                      '仅歧义商品按「待核对」处理（识别问题，盲目启用会混入错误价格）。' % (
                          bridge.get('new', 0), bridge.get('identity_changed', 0),
                          bridge.get('ambiguous', 0)))
            else:
                print('[主选品目录] 价册身份无变化，人工状态与分类全部按稳定身份沿用')
        else:
            print('[警告] --no-catalog-refresh：直接用基准目录，价册更新后可能按旧序号错配')
        pool = work / 'products_active.jsonl'
        print(f'[主选品目录] 本次生效目录：{catalog}')
        run('pool_catalog.py', 'apply', '--pool', full_pool,
            '--catalog', catalog, '--out', pool,
            '--report', work / 'catalog_apply.json')
        (work / 'catalog_context.json').write_text(json.dumps({
            'enabled': True,
            'baseline_path': str(baseline_catalog),
            'path': str(catalog),
            'refreshed_from_current_pool': not args.no_catalog_refresh,
            'refresh_report': str(work / 'catalog_refresh.json') if refresh_report else '',
            'online_document_modified': bool(refresh_report and refresh_report.get('online_document_modified')),
            'pool': str(pool),
            'classification_version': catalog_runtime.CATALOG_VERSION,
        }, ensure_ascii=False, indent=2), encoding='utf-8')
    else:
        print('[主选品目录] 本次按 --no-catalog 显式回退全量产品池')

    # 1.6) 品类槽位条件防呆（固定口径 38，2026-12-10）：在枚举前按全活跃池归一化品类
    # clause，写出 work/rules.normalized.json（保留原始 rules 不覆盖）；gen/render/qc
    # 统一改用该路径。命令行打印纠正条数与死条件结论；死条件闸门按 guard 处置。
    import slot_cond
    if args.slot_cond_normalize is False:
        rules.setdefault('other', {})['slot_cond_normalize'] = False
    if args.dead_slot_guard:
        rules.setdefault('other', {})['dead_slot_guard'] = args.dead_slot_guard
    _sc_pool_rows = slot_cond.load_pool(pool)
    rules_norm, _sc_report = slot_cond.normalize_rules(
        rules, _sc_pool_rows, dead_guard=(args.dead_slot_guard or None))
    rules_normalized = work / 'rules.normalized.json'
    rules_normalized.parent.mkdir(parents=True, exist_ok=True)
    rules_normalized.write_text(json.dumps(rules_norm, ensure_ascii=False, indent=2), encoding='utf-8')
    print('[品类条件防呆] guard=%s｜扫描品类 clause %d 条｜自动纠正 %d 条｜剩余死条件 %d 条｜'
          '偏窄提示 %d 条｜归一化 rules → %s'
          % (_sc_report['guard'], _sc_report['total_clauses'], _sc_report['n_changed'],
             _sc_report['n_dead'], len(_sc_report['narrow']), rules_normalized.name))
    rules_path = rules_normalized  # gen / render / qc 统一改用归一化后的 rules

    # 2) 枚举（--skip-gen 时直接用现成 combos.json，用于人工精准微调）
    if args.skip_gen:
        if not combos.exists():
            print(f'[中止] --skip-gen 但缺少 {combos}')
            sys.exit(2)
        print(f'[跳过枚举] 直接使用 {combos}')
    else:
        gen_args = ['--pool', pool, '--rules', rules_path]
        if args.engine:
            gen_args += ['--engine', args.engine]
        if catalog:
            gen_args += ['--catalog', catalog]
        if args.fixed_sets:
            gen_args.append('--fixed-sets')
        if args.no_fixed_sets:
            gen_args.append('--no-fixed-sets')
        if args.no_always_sets:
            gen_args.append('--no-always-sets')
        if args.no_brand_sets:
            gen_args.append('--no-brand-sets')
        if args.brand_sets:
            gen_args.append('--brand-sets')
        if args.no_scene_cluster:
            gen_args.append('--no-scene-cluster')
        if args.date_prefer is True:
            gen_args.append('--date-prefer')
        if args.date_prefer is False:
            gen_args.append('--no-date-prefer')

        # 口径 50（2026-12-11）：多档/多场景任务，正式跑前先过 estimate-only 预估闸门
        gate = (args.estimate_gate if args.estimate_gate is not None
                else bool((rules.get('other') or {}).get('estimate_gate', True)))
        multi, why = looks_multi(rules)
        # 口径50披露落盘：把预估闸门状态写进 rules.normalized.json，供说明页/汇报自证。
        # 不写回原始 rules.json；gen/render/qc 都读归一化规则，三端同源。
        def _write_est_status(status, reason=''):
            rules_norm['_estimate_gate'] = {
                'enabled': bool(gate), 'multi': bool(multi), 'why': why,
                'status': status, 'reason': reason,
            }
            rules_normalized.write_text(
                json.dumps(rules_norm, ensure_ascii=False, indent=2), encoding='utf-8')

        if gate and multi:
            _write_est_status('running', '多档/多场景，预估进行中')
            print(f'\n[预估闸门] 多档/多场景任务（{why}）→ 先预估，不塌套数再正式跑')
            rc_est = run('gen_combo.py', *gen_args, '--estimate-only', allow_fail=True)
            if rc_est != 0:
                _write_est_status('failed', '预估未通过（退出码 %d）' % rc_est)
                print('\n[中止] 预估未通过（退出码 %d）：有场景少出套数或固定套预算冲突。' % rc_est)
                print('按口径 50 的处置——先改规则再预估，不许拿正式跑当试错：')
                print('  · 少出套数：放宽 ratio_min / 扩槽 / 收窄档位价格带 / 提 slots[].top（当前收紧过就调回）')
                print('  · 固定套预算冲突（口径 43 同源）：回退旧机制 / --no-fixed-sets 本次不出 / 提预算改 rules')
                print('  · 确实要先看一版：确认后加 --no-estimate-gate 再跑，汇报里写明「本版未做正式跑前预估」')
                sys.exit(8)
            _write_est_status('passed', '多档/多场景预估通过（退出码 0）')
            print('[预估闸门] 通过（退出码 0：各场景可出满、无固定套预算冲突）→ 进正式枚举')
        elif not gate:
            _write_est_status('off', 'other.estimate_gate=false / --no-estimate-gate，用户已拍板关闭')
            print('[预估闸门] 已关闭（other.estimate_gate=false / --no-estimate-gate）'
                  '→ 本版未做正式跑前预估，汇报须披露')
        else:
            _write_est_status('not_required', '单场景单档：口径50不强制预估闸门')

        run('gen_combo.py', *gen_args, '--out', combos)

        # 降级放宽留痕（2026-12-11）：gen 产生的放宽 trace 回写进 rules.normalized.json 的
        # _fallback_trace（保留原始 rules 不覆盖），供 QC ⑳ 与说明页比对留档
        try:
            _fb_cj = json.loads(combos.read_text(encoding='utf-8'))
            _fb = (_fb_cj.get('meta') or {}).get('fallback_relax') or {}
            if _fb.get('trace'):
                rules_norm['_fallback_trace'] = _fb['trace']
                rules_normalized.write_text(
                    json.dumps(rules_norm, ensure_ascii=False, indent=2), encoding='utf-8')
                print('[降级放宽] trace %d 级（triggered=%s）→ %s（_fallback_trace）'
                      % (len(_fb['trace']), bool(_fb.get('triggered')),
                         rules_normalized.name))
        except Exception as _fb_exc:  # noqa: BLE001
            print('[warn] 降级放宽 trace 回写失败：%s' % _fb_exc)

    # 2.2) 固定套预算前置预检（skillopt4 2026-12-10，固定口径 43，默认已开）：
    # gen 枚举阶段就已算出每条固定套「最低可凑 vs 预算上限」（kind=budget＝锚点有货但预算装不下），
    # 这里在渲染/质检前就把结构性冲突拦下——避免像 2026-12-10 老年 85 元单那样渲染+QC 走完才 FAIL。
    # 冲突时不许静默放宽：三条合规路径由用户拍板后改配置重跑；确认跳过本预检可写
    # rules.other.fixed_set_preflight=false 或加 --no-fixed-preflight。
    if args.no_fixed_preflight or not bool(
            (rules.get('other') or {}).get('fixed_set_preflight', True)):
        print('[固定套预检] 已关闭（--no-fixed-preflight / other.fixed_set_preflight=false）')
    else:
        cj = json.loads(combos.read_text(encoding='utf-8'))
        meta = cj.get('meta') or {}
        budget_blocked = []
        for _gk in ('fixed_always', 'fixed_brand'):
            for it in (meta.get(_gk) or {}).get('items') or []:
                if it.get('status') == 'skipped' and it.get('kind') == 'budget':
                    budget_blocked.append(it)
        for it in ((meta.get('seasonal') or {}).get('fixed_sets') or {}).get('items') or []:
            if it.get('status') == 'skipped' and it.get('kind') == 'budget':
                budget_blocked.append(it)
        if budget_blocked:
            print('\n[中止] 固定套预算前置预检：%d 条固定套「锚点有货但最低可凑已超预算」——'
                  '继续渲染+质检必然 FAIL（本预检退出码 7）。' % len(budget_blocked))
            for it in budget_blocked:
                print('  %s「%s」（%s档）：%s'
                      % (it.get('id'), it.get('name'), it.get('tier') or '-', it.get('reason')))
            print('合规修复三选一（由用户拍板，不许静默放宽、不许换锚点品牌顶替）：')
            print('  A) rules.other.fixed_sets_price_follow=false —— 回退旧机制，'
                  '固定套按各自配置价出独立「固定套」档（与主档并存，须披露）')
            print('  B) 命令行加 --no-always-sets --no-brand-sets —— 本单跳过固定套（需用户同意，汇报点名）')
            print('  C) 调档位预算区间（改 rules 的 sum_min/sum_max）重跑')
            print('确认跳过本预检：rules.other.fixed_set_preflight=false 或 --no-fixed-preflight。')
            sys.exit(7)
        print('[固定套预检] 通过：无「预算装不下」的固定套冲突')

    # 2.5) 产品图片：先吃快照里的图缓存（原件原图 700–1200px 优先），缺的才联网导
    pics_dirs = pic_dirs_for(work)
    if args.no_pics:
        print('\n[跳过] 用户指定 --no-pics：交付表无产品图（QC 会按 require_image 判失败）')
    else:
        if args.origin_dl and not args.no_origin:
            oargs = ['--dl', args.origin_dl, '--work', str(work)]
            if args.origin_login:
                oargs.append('--login')
            rc0 = run('fetch_origin.py', *oargs, allow_fail=True)
            if rc0 != 0:
                print('[提示] 原件没取到，继续走在线导图（清晰度上限 100–260px）')
        pics_args = ['--work', work]
        if args.pics_url:
            pics_args += ['--url', args.pics_url]
        if args.force_pics:
            pics_args += ['--force']
        if not args.allow_missing_pics:
            pics_args += ['--strict']
        rc = run('fetch_pics.py', *pics_args, allow_fail=True)
        if rc != 0 and not args.allow_missing_pics:
            print('\n[中止] 产品图片没抓齐，交付表会缺图/图品名错位。处理办法：')
            print(f'  python {HERE / "fetch_pics.py"} --work {work}    # 看缺哪些、重跑只补缺的')
            print('  仍失败的看 SKILL.md「产品图片」排错表（灰底占位=没滚进视口；超时=分表跑 --sheet）')
            print('确实要交一张没图的表，再加 --allow-missing-pics。')
            sys.exit(1)
        if rc != 0:
            print('[警告] 图片未抓齐，按用户/参数要求继续（图-品名对齐仍需 QC 通过）')

    # 3) 首轮渲染（无质检结论）
    tmp_out = out_dir / '方案_初稿.xlsx'
    snap_args = ['--snapshot', snapshot] if snapshot.exists() else []
    run('render_combo.py', '--pool', pool, '--combos', combos, '--images', images,
        '--sources', sources, '--rules', rules_path, '--out', tmp_out,
        '--pics', pics_dirs, *snap_args)

    # 4) 质检（不通过则中止，不交付）
    qc_args = ['--pool', pool, '--combos', combos, '--sources', sources,
               '--rules', rules_path, '--xlsx', tmp_out, '--out', qc, '--pics', pics_dirs]
    if catalog:
        qc_args += ['--catalog', catalog]
    rc = run('qc_combo.py', *qc_args, allow_fail=True)
    if rc != 0:
        print('\n[中止] 质检未通过，已停止生成交付文件。修复后重跑。')
        sys.exit(1)

    # 5) 带质检结论正式渲染
    # skillopt4（2026-12-10）：交付名消毒——rules.name 里带「/」等非法文件名字符时
    # 会被 Path 当目录分隔符，输出文件被切碎到意外子目录（老年 85 单实测踩坑）。
    import re as _re
    name = str(args.name or rules.get('name') or '产品组合方案')
    _safe = _re.sub(r'[\\/:*?"<>|]', '-', name).strip()
    if _safe != name:
        print('[提示] 交付名含非法文件名字符（如「/」），已替换为「-」：%s' % _safe)
    name = _safe or '产品组合方案'
    final = out_dir / f'{name}.xlsx'
    run('render_combo.py', '--pool', pool, '--combos', combos, '--images', images,
        '--sources', sources, '--rules', rules_path, '--out', final,
        '--qc-report', qc, '--pics', pics_dirs, *snap_args)

    # 6) 终检（针对正式文件再跑一遍）
    final_qc_args = ['--pool', pool, '--combos', combos, '--sources', sources,
                     '--rules', rules_path, '--xlsx', final, '--out', qc, '--pics', pics_dirs]
    if catalog:
        final_qc_args += ['--catalog', catalog]
    run('qc_combo.py', *final_qc_args)

    # 6.2) 假空体检：表内「/」必须真的是「价册原表为空」（固定口径 37，2026-12-10）
    # qc_combo 的逐格核对拿渲染记录当基准，属自证；这里回到价册原文 products.jsonl 再比一次，
    # 专抓「记录装配时丢字段 → 被空值兜底静默补成 /」这类假空。
    src_pool = (work / 'products.jsonl') if (work / 'products.jsonl').exists() else pool
    run('qc_fake_slash.py', '--pool', src_pool, '--xlsx', final, '--quiet')
    # Excel 兼容版默认不生成（用户 2026-12-10 拍板：交付表接收方基本都用 WPS）；
    # 只有 rules.other.excel_compat_copy=true 才体检/复制兼容版，杜绝误交付旧兼容版。
    excel_compat = bool((rules.get('other') or {}).get('excel_compat_copy', False))
    _compat = final.with_name(final.stem + '（Excel兼容版）.xlsx')
    print(f'[交付文件口径] {"主文件 + Excel兼容版" if excel_compat else "仅主文件"}'
          f'（rules.other.excel_compat_copy={excel_compat}）')
    if excel_compat and _compat.exists():
        run('qc_fake_slash.py', '--pool', src_pool, '--xlsx', _compat, '--quiet')

    # 6.5) 用户明确要求时，把会话目录写回基准目录（先留带时间戳的备份）
    if args.update_baseline and catalog and baseline_catalog and catalog != baseline_catalog:
        from datetime import datetime
        backup = baseline_catalog.with_name(
            baseline_catalog.name + '.bak_' + datetime.now().strftime('%Y%m%d_%H%M%S'))
        shutil.copy2(baseline_catalog, backup)
        shutil.copy2(catalog, baseline_catalog)
        print(f'[主选品目录] 已更新基准目录：{baseline_catalog}')
        print(f'[主选品目录] 旧版备份：{backup}')

    # 7) 交付
    deliver = Path(args.deliver_dir).resolve() if args.deliver_dir else out_dir
    deliver.mkdir(parents=True, exist_ok=True)
    dst = deliver / final.name
    if dst != final:
        shutil.copy2(final, dst)
    compat = final.with_name(final.stem + '（Excel兼容版）.xlsx')
    if excel_compat and compat.exists() and deliver != out_dir:
        shutil.copy2(compat, deliver / compat.name)

    st = json.loads(qc.read_text(encoding='utf-8'))
    print(f'\n== 完成 == {st["rows"]} 行明细，图片 {st["images_ok"]}/{st["rows"]} 对齐')
    print(f'  交付：{dst}')
    if excel_compat and compat.exists():
        print(f'  兼容版：{deliver / compat.name}')


if __name__ == '__main__':
    main()
