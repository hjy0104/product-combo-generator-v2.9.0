# -*- coding: utf-8 -*-
"""一键重建「价册快照预热」定时任务（换机器 / 换账号 / 快照目录被清后恢复用）

它做三件事：
  ① 环境自检：脚本、源清单、缓存目录、磁盘余量、Chrome 登录态 profile、当前快照状态
  ② 判活跃 + 生成任务规格：把名称 / 周期 / 命令 / 提示词写成 preheat_task.json，
     并给出「本轮该不该下载」的裁决（工作日默认下、周末需检测到活动、长期闲置休眠）
  ③ 需要时立刻预热一次：--run 先按需判定，该下才调 sync_snapshot.py 把两册拉成 FRESH

定时注册这一步**不在本脚本内**：WorkBuddy 的定时任务只能由客户端的任务工具创建，
本脚本负责把它变成一条命令 + 一份规格文件，注册时按规格落一次即可。

用法：
    python setup_preheat.py                    # 只自检 + 打印任务规格（默认，含活跃判定）
    python setup_preheat.py --json             # 自检结果用 JSON 输出（给自动化读）
    python setup_preheat.py --interval 3       # 生成每 3 小时一版的规格（默认 2 小时）
    python setup_preheat.py --write-spec       # 把规格写到 <cache>/preheat_task.json
    python setup_preheat.py --run              # 按需预热一次（智能判定该不该下）
    python setup_preheat.py --run --force      # 无视新鲜度，强制重拉两册
    python setup_preheat.py --activity         # 只看活跃判定，不下载
    python setup_preheat.py --mark-active      # 写开工心跳（接单时先跑，周末靠它判定）
    python setup_preheat.py --no-smart --run   # 退回老的「工作日每 N 小时都下」模式

按需策略（默认 smart）：
    ① 工作日（周一至周五）默认预热——随开随用；
    ② 周末默认不下载，只有最近 --active-hours（默认 12）内有任务活动才预热；
    ③ 连续 --idle-days（默认 3）天完全无活动就休眠，等下次 --mark-active 复活。
    判定信号：开工心跳 > build/ 产物 mtime > build/ 目录 mtime，全是 stat，毫秒级、零流量。

退出码：
    0 就绪（可注册 / 可预热）
    1 环境不满足（缺脚本、缺源清单、磁盘不足、Python 太旧）
    3 登录态缺失（需要先跑一次 --login 扫码）
    4 预热执行失败（仅 --run 出现，附日志尾部）
"""
import argparse
import json
import shutil
import subprocess
import sys
from datetime import datetime
from pathlib import Path

HERE = Path(__file__).resolve().parent
SKILL = HERE.parent
CACHE = Path.home() / '.workbuddy' / 'cache' / 'product-combo-generator'
SNAP = CACHE / 'snapshots'
PROFILE = CACHE / 'chrome-profile'
PREHEAT_WORK = CACHE / 'preheat_work'
CONFIG = SKILL / 'assets' / 'sources.config.json'
SYNC = HERE / 'sync_snapshot.py'
SPEC_FILE = CACHE / 'preheat_task.json'

MIN_DISK_GB = 3.0          # 两册覆盖写，峰值需要 ~1.8GB + 余量
TASK_NAME = '价册快照预热（组合方案提速）'
HEARTBEAT = CACHE / 'preheat_heartbeat.json'   # 开工心跳：接单时写一次，周末靠它判定「在干活」
STATE = CACHE / 'preheat_state.json'           # 预热心跳：记录每周期是否真下了、为什么跳过

# 活动信号：这些文件一被写就说明刚跑过流水线（mtime 即「最近开工时间」）
ACTIVITY_FILES = ('products.jsonl', 'combos.json', 'qc.json',
                  'catalog_current.json', 'rules.normalized.json')


def ok(msg):
    return {'level': 'ok', 'msg': msg}


def warn(msg):
    return {'level': 'warn', 'msg': msg}


def bad(msg):
    return {'level': 'bad', 'msg': msg}


def _read_ts(path):
    """读心跳文件里的时间戳，读不到返回 None"""
    try:
        d = json.loads(path.read_text(encoding='utf-8'))
        ts = datetime.fromisoformat(str(d.get('ts')))
        return ts.astimezone() if ts.tzinfo is None else ts
    except Exception:
        return None


def _write_state(**kw):
    """写预热状态（不影响判定，失败只告警）"""
    try:
        STATE.parent.mkdir(parents=True, exist_ok=True)
        STATE.write_text(json.dumps(
            dict(kw, ts=datetime.now().astimezone().isoformat(timespec='seconds')),
            ensure_ascii=False, indent=2), encoding='utf-8')
    except Exception:
        pass


def detect_activity(hours=12, now=None):
    """判定「最近是否在干活」——用于决定周末/长期闲置要不要预热。

    信号优先级：开工心跳（我接单时写） > build/ 下流水线产物 mtime > build/ 目录本身。
    全部只读 stat，不解析内容，毫秒级。

    返回 (active, latest_dt, source_desc)
    """
    now = now or datetime.now().astimezone()
    cands = []

    hb = _read_ts(HEARTBEAT)
    if hb:
        cands.append((hb, '开工心跳'))

    build = SKILL / 'build'
    for name in ACTIVITY_FILES:
        f = build / name
        try:
            if f.exists():
                cands.append((datetime.fromtimestamp(f.stat().st_mtime).astimezone(), f'build/{name}'))
        except Exception:
            pass
    try:
        if build.exists():
            cands.append((datetime.fromtimestamp(build.stat().st_mtime).astimezone(), 'build/ 目录'))
    except Exception:
        pass

    if not cands:
        return False, None, '无任何活动痕迹（本机还没跑过流水线）'

    latest, src = max(cands, key=lambda kv: kv[0])
    age_h = (now - latest).total_seconds() / 3600
    return age_h <= hours, latest, f'{src}｜{max(age_h, 0.0):.1f}h 前'


def smart_verdict(args, today=None):
    """智能预热裁决：返回 (should_preheat, reason, detail)

    规则（写给用户看的原话就是这三条）：
      1. 工作日（周一至周五）：默认预热 —— 你说正常工作日都要干活，随开随用。
      2. 周末：默认不下载，只有「最近 active_hours 内有活动」才预热 —— 临时周末加班也能命中。
      3. 长期闲置：不管星期几，连续 idle_days 天完全没活动就休眠，等下次开工再复活。

    today 仅供测试注入（默认取当前时间）。
    """
    now = today or datetime.now().astimezone()
    active, latest, src = detect_activity(args.active_hours, now=now)
    is_workday = now.weekday() < 5
    wd = '一二三四五六日'[now.weekday()]

    # 休眠判定：最近一次活动距今超过 idle_days 天
    if latest is not None:
        idle_days = (now - latest).total_seconds() / 86400
        if idle_days > args.idle_days:
            return False, 'idle', (f'周{wd}｜连续 {idle_days:.1f} 天无任务活动'
                                   f'（阈值 {args.idle_days} 天）→ 休眠，不下 1.7GB')
    if is_workday:
        return True, 'workday', f'周{wd} 工作日｜默认预热（最近活动：{src}）'
    if active:
        return True, 'weekend_active', f'周{wd} 周末｜检测到活动（{src}）→ 预热'
    return False, 'weekend_idle', f'周{wd} 周末｜最近 {args.active_hours}h 窗口内无任务活动 → 跳过，不下载'


def _dir_stat(d):
    """返回 (字节数, 文件数)；目录不存在给 (0, 0)。只 stat，不读内容。"""
    total = n = 0
    if not d.exists():
        return 0, 0
    try:
        for f in d.rglob('*'):
            try:
                if f.is_file():
                    total += f.stat().st_size
                    n += 1
            except OSError:
                pass
    except OSError:
        pass
    return total, n


def _mb(b):
    return f'{b / 1024 ** 2:.0f} MB' if b < 1024 ** 3 else f'{b / 1024 ** 3:.2f} GB'


def disk_report():
    """快照磁盘占用明细（回答「占多少空间、会不会越积越多」）"""
    print('[磁盘占用]')
    grand = 0
    for tag in ('A', 'B'):
        d = SNAP / tag
        if not d.exists():
            print(f'  {tag} 册：还没有本地快照')
            continue
        cur = d / 'current.xlsx'
        prev = d / 'prev.xlsx'
        parts = []
        if cur.exists():
            parts.append(f'当前快照 {_mb(cur.stat().st_size)}')
            grand += cur.stat().st_size
        if prev.exists():
            parts.append(f'上一版 {_mb(prev.stat().st_size)}（--keep-prev 才留）')
            grand += prev.stat().st_size
        res = [p for p in ('download.xlsx', 'download.part', 'current.xlsx.tmp') if (d / p).exists()]
        if res:
            rb = sum((d / p).stat().st_size for p in res)
            parts.append(f'⚠ 临时残留 {", ".join(res)} {_mb(rb)}（可删，下次刷新会清）')
            grand += rb
        ob, on = _dir_stat(d / 'origin')
        if ob:
            parts.append(f'原件 {_mb(ob)}（{on} 个）')
            grand += ob
        pb, pn = _dir_stat(d / 'pics_origin')
        if pb:
            parts.append(f'抽取原图 {_mb(pb)}（{pn} 张）')
            grand += pb
        print(f'  {tag} 册：' + '｜'.join(parts))

    other_b, other_n = _dir_stat(CACHE / 'preheat_work')
    print(f'  预热工作目录 {_mb(other_b)}（中间文件，可删）')
    print(f'  合计约 {_mb(grand)}')
    print(f'  磁盘余量 {shutil.disk_usage(str(CACHE)).free / 1024 ** 3:.1f} GB')
    print('  说明：current.xlsx 是**就地覆盖**（先落 download.xlsx 再替换），旧的不会留；'
          '峰值 = 旧 + 新共存，即单册大小再多一份。抽取原图是**增量复用**（同图跳过），'
          '换季新品会缓慢增加，没有自动清理。')


def check_env():
    """环境自检，返回 (items, exit_code)"""
    items = []

    # Python 版本
    if sys.version_info >= (3, 8):
        items.append(ok(f'Python {sys.version.split()[0]}'))
    else:
        items.append(bad(f'Python {sys.version.split()[0]}，需要 3.8+'))

    # 流水线脚本
    items.append(ok(f'sync_snapshot.py 就位（{SYNC}）') if SYNC.exists()
                 else bad(f'缺 sync_snapshot.py：{SYNC}'))

    # 源清单
    tags = []
    if CONFIG.exists():
        try:
            cfg = json.loads(CONFIG.read_text(encoding='utf-8'))
            tags = list((cfg.get('items') or {}).keys())
            ttl = cfg.get('ttl_hours')
            items.append(ok(f'源清单就位：{", ".join(tags) or "空"}｜默认 TTL {ttl}h'))
            missing = [t for t, it in (cfg.get('items') or {}).items()
                       if not str(it.get('url') or '').strip()]
            if missing:
                items.append(bad(f'源清单里这些源没有 url：{", ".join(missing)}'))
        except Exception as exc:
            items.append(bad(f'源清单解析失败：{exc}'))
    else:
        items.append(bad(f'缺源清单：{CONFIG}'))

    # 缓存目录可写
    try:
        CACHE.mkdir(parents=True, exist_ok=True)
        PREHEAT_WORK.mkdir(parents=True, exist_ok=True)
        probe = PREHEAT_WORK / '.write_probe'
        probe.write_text('ok', encoding='utf-8')
        probe.unlink()
        items.append(ok(f'缓存目录可写（{CACHE}）'))
    except Exception as exc:
        items.append(bad(f'缓存目录不可写：{exc}'))

    # 磁盘余量
    try:
        free_gb = shutil.disk_usage(str(CACHE if CACHE.exists() else Path.home())).free / 1024 ** 3
        if free_gb >= MIN_DISK_GB:
            items.append(ok(f'磁盘余量 {free_gb:.1f} GB（阈值 {MIN_DISK_GB} GB）'))
        else:
            items.append(bad(f'磁盘余量仅 {free_gb:.1f} GB，低于阈值 {MIN_DISK_GB} GB'))
    except Exception as exc:
        items.append(warn(f'磁盘余量读不到：{exc}'))

    # 登录态 profile（决定能否无人值守）
    if PROFILE.exists():
        size_mb = sum(f.stat().st_size for f in PROFILE.rglob('*')
                      if f.is_file()) / 1024 ** 2 if PROFILE.is_dir() else 0
        if size_mb > 1:
            items.append(ok(f'浏览器 profile 存在（{size_mb:.0f} MB），可无人值守'))
        else:
            items.append(warn('浏览器 profile 存在但几乎是空的，可能还没登录过'))
    else:
        items.append(warn(f'没有专用 profile：{PROFILE}；'
                          f'先跑一次 python sync_snapshot.py --auto --work build --login 扫码'))

    # 当前快照状态
    now = datetime.now().astimezone()
    for tag in (tags or ['A', 'B']):
        meta = SNAP / tag / 'meta.json'
        xlsx = SNAP / tag / 'current.xlsx'
        if not meta.exists() or not xlsx.exists():
            items.append(warn(f'{tag} 册还没有本地快照，注册后第一次跑会完整拉一版'))
            continue
        try:
            m = json.loads(meta.read_text(encoding='utf-8'))
            fetched = datetime.fromisoformat(str(m.get('fetched_at')))
            if fetched.tzinfo is None:
                fetched = fetched.astimezone()
            age_h = (now - fetched).total_seconds() / 3600
            size_mb = xlsx.stat().st_size / 1024 ** 2
            state = 'FRESH' if age_h <= 2 else 'STALE'
            line = f'{tag} 册快照 {size_mb:.0f} MB｜{fetched:%m-%d %H:%M} 拉取｜已 {age_h:.1f}h（{state}）'
            items.append(ok(line) if state == 'FRESH' else warn(line + '，可先 --run 预热一次'))
        except Exception as exc:
            items.append(warn(f'{tag} 册快照元数据读不到：{exc}'))

    level = {i['level'] for i in items}
    if 'bad' in level:
        code = 1
    elif any(i['msg'].startswith('没有专用 profile') for i in items):
        code = 3
    else:
        code = 0
    return items, code


def build_spec(interval, smart=True):
    """生成定时任务规格（name / rrule / command / prompt）

    smart=True：一周七天都触发，但脚本自己判定该不该下（工作日默认下、周末需检测到活动、
    长期闲置休眠）。周末空转只是一次 stat，无流量、秒退。
    """
    if smart:
        cmd = (f'python "{HERE.joinpath("setup_preheat.py").as_posix()}" --run --smart')
        rrule = f'FREQ=HOURLY;INTERVAL={interval}'
        head = ('任务：按需预热「产品组合生成器」的两册价册本地快照——工作日默认预热，'
                '周末只有检测到最近有任务活动时才预热，长期没任务自动休眠。\n\n')
        judge = (
            '判定与处理（脚本已内置智能裁决，你只需转述）：\n'
            '1. 退出码 0 且日志出现「跳过」：本轮不下载（周末无活动 / 长期闲置休眠）。'
            '这**不是失败**，一行转述原因即可，例如「周末无任务活动，跳过预热」。\n'
            '2. 退出码 0 且日志出现「已新鲜」：快照本来就在保鲜期内，跳过，一行说明。\n'
            '3. 退出码 0 且真的下载了：报两册 fetched_at 与耗时。\n'
        )
    else:
        cmd = (f'python "{SYNC.as_posix()}" --auto --ttl 1 '
               f'--work "{PREHEAT_WORK.as_posix()}"')
        rrule = f'FREQ=HOURLY;INTERVAL={interval};BYDAY=MO,TU,WE,TH,FR'
        head = ('任务：预热「产品组合生成器」的两册价册本地快照，让用户随时开单都能直接命中新鲜快照'
                '（FRESH），避免任务途中冷启动重下约 1.7GB、等 4–7 分钟。\n\n')
        judge = (
            '判定与处理：\n'
            '1. 退出码 0：读 snapshots/A/meta.json 与 snapshots/B/meta.json 的 fetched_at，'
            '报告两册快照时间；因未过期而跳过时一行说明「已新鲜，跳过」。\n'
        )

    prompt = (
        head
        + f'执行（Git Bash，路径含空格必须加引号）：\n{cmd}\n\n'
        + judge +
        '4. 退出码 3 或日志要求扫码：专用 Chrome profile 登录态失效。不要尝试开窗口扫码，'
        '直接报告「登录态失效，需要用户在会话中跑一次 sync_snapshot.py --auto --work build --login 扫码」。\n'
        '5. 其他非零退出码：报告退出码 + 日志最后 15 行摘要，最多重试一次。\n'
        '6. 提示专用 Chrome profile 被占用（有任务正在跑）：跳过并报告「有任务占用 profile，本周期跳过」。\n\n'
        '硬性约束：只做快照刷新。不要跑 run_pipeline、不要生成方案、不要改任何 rules.json / assets / 技能脚本；'
        '不要删除 snapshots 目录下任何文件（快照就地覆盖）。报告简短，不贴全量日志。'
    )
    return {
        'name': TASK_NAME,
        'schedule_type': 'recurring',
        'rrule': rrule,
        'status': 'ACTIVE',
        'interval_hours': interval,
        'smart': smart,
        'command': cmd,
        'work_dir': str(PREHEAT_WORK),
        'snapshot_dir': str(SNAP),
        'prompt': prompt,
        'generated_at': datetime.now().astimezone().isoformat(timespec='seconds'),
        'note': '定时注册需由 WorkBuddy 任务工具按本规格创建一次；脚本本身不注册。',
    }


def run_preheat(force):
    """自检通过后立即预热一次，返回退出码"""
    cmd = [sys.executable, str(SYNC), '--auto', '--ttl', '1', '--work', str(PREHEAT_WORK)]
    if force:
        cmd.append('--force')
    print('\n▶ 立即预热：' + ' '.join(cmd), flush=True)
    r = subprocess.run(cmd)
    if r.returncode == 0:
        for tag in ('A', 'B'):
            meta = SNAP / tag / 'meta.json'
            if meta.exists():
                try:
                    m = json.loads(meta.read_text(encoding='utf-8'))
                    print(f'  ✓ {tag} 册 → {m.get("fetched_at")}')
                except Exception:
                    pass
    else:
        print(f'  × 预热失败，退出码 {r.returncode}')
    return r.returncode


def main():
    ap = argparse.ArgumentParser(description='一键重建价册快照预热定时任务')
    ap.add_argument('--interval', type=int, default=2,
                    help='预热周期（小时，默认 2；建议不超过 2，超过会有 STALE 窗口）')
    ap.add_argument('--json', action='store_true', help='自检结果用 JSON 输出')
    ap.add_argument('--write-spec', action='store_true', help='把任务规格写到 preheat_task.json')
    ap.add_argument('--run', action='store_true', help='自检通过后立即预热一次（配合 --smart 则先判该不该下）')
    ap.add_argument('--force', action='store_true', help='配合 --run：无视新鲜度强制重拉')
    ap.add_argument('--check-only', action='store_true', help='只自检，不打印规格')
    ap.add_argument('--no-smart', action='store_true',
                    help='关掉智能裁决：退回「工作日每 N 小时都下」的老模式')
    ap.add_argument('--smart', action='store_true',
                    help='（默认已开启；保留此参数以便显式声明，无副作用）')
    ap.add_argument('--active-hours', type=float, default=12.0,
                    help='周末判定「在干活」的回看窗口（小时，默认 12）')
    ap.add_argument('--idle-days', type=float, default=3.0,
                    help='连续多少天完全无活动就休眠（默认 3，工作日也停）')
    ap.add_argument('--activity', action='store_true', help='只看活跃判定，不下载')
    ap.add_argument('--disk', action='store_true', help='只报快照磁盘占用明细（不联网、不下载）')
    ap.add_argument('--mark-active', action='store_true',
                    help='写开工心跳（接到方案任务时先跑一次，周末预热靠它判定）')
    args = ap.parse_args()

    if args.disk:
        disk_report()
        sys.exit(0)

    if args.mark_active:
        _write_state(event='mark_active', heartbeat=True)
        HEARTBEAT.parent.mkdir(parents=True, exist_ok=True)
        HEARTBEAT.write_text(json.dumps(
            {'ts': datetime.now().astimezone().isoformat(timespec='seconds'),
             'src': 'setup_preheat --mark-active'}, ensure_ascii=False, indent=2),
            encoding='utf-8')
        print(f'[心跳] 已记录开工时间 {datetime.now():%m-%d %H:%M}')

    smart = not args.no_smart
    should, reason, detail = smart_verdict(args) if smart else (True, 'always', '未启用智能裁决')

    if args.activity:
        print(f'[活跃判定] {"该预热" if should else "先不预热"}｜{detail}')
        sys.exit(0)

    items, code = check_env()
    spec = build_spec(args.interval, smart=smart)

    if args.json:
        print(json.dumps({'ready': code == 0, 'exit_code': code,
                          'checks': items, 'task': spec,
                          'smart': {'enabled': smart, 'should_preheat': should,
                                    'reason': reason, 'detail': detail}},
                         ensure_ascii=False, indent=2))
    else:
        print('[环境自检]')
        mark = {'ok': '✓', 'warn': '!', 'bad': '×'}
        for it in items:
            print(f'  {mark[it["level"]]} {it["msg"]}')

        if smart:
            print(f'\n[活跃判定] {"该预热" if should else "先不预热"}｜{detail}')
        else:
            print('\n[活跃判定] 未启用（--no-smart：工作日每周期都下）')

        if not args.check_only:
            print('\n[定时任务规格]')
            print(f'  名称：{spec["name"]}')
            mode = '智能按需（7 天触发，脚本判定是否下载）' if smart else '固定工作日'
            print(f'  周期：每 {spec["interval_hours"]} 小时｜{mode}：{spec["rrule"]}')
            print(f'  命令：{spec["command"]}')
            print('  下一步：把这份规格交给 WorkBuddy 的任务工具注册一次即可；'
                  '已注册过则用本规格核对/覆盖，不必重复建。')

        verdict = {0: '就绪', 1: '环境不满足，先按上面 × 项修',
                   3: '登录态缺失，先扫码一次'}[code]
        print(f'\n[结论] {verdict}')

    if args.write_spec:
        SPEC_FILE.write_text(json.dumps(spec, ensure_ascii=False, indent=2), encoding='utf-8')
        print(f'[规格] 已写入 {SPEC_FILE}')

    if args.run:
        if code != 0:
            print('[跳过预热] 自检未通过，先修环境')
            sys.exit(code)
        if not should:
            _write_state(event='skip', reason=reason, detail=detail)
            print(f'\n[跳过预热] {detail}')
            print('  说明：这是按需策略的正常结果，不是失败。下次开工跑一次 '
                  '`setup_preheat.py --mark-active` 就会恢复预热。')
            sys.exit(0)
        rc = run_preheat(args.force)
        _write_state(event='done' if rc == 0 else 'fail', rc=rc, reason=reason, detail=detail)
        if rc != 0:
            sys.exit(4)
        print(f'[预热完成] {detail}')

    sys.exit(code)


if __name__ == '__main__':
    main()
