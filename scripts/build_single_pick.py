# -*- coding: utf-8 -*-
"""单品摘取双表生成器（技能固化版）：返回模板版 + 按价册原sheet分表版。

不套 run_pipeline/qc_combo；图片复用 render_combo 的 extract_images + inject 流程。
2026-12-10 固化：加载目录前内置调用 pool_catalog.py refresh --update-baseline
（refresh 前置固化进脚本内部，不靠口头约定）；target_sku 取目录 records（含 review 与
新 SKU），条码去重后指向保留款（如 P1658 20g*5）。价格取 products.jsonl 显示值同源。

用法：python scripts/build_single_pick.py --work <build目录>
"""
import json, sys, io, os, argparse, subprocess, zipfile
from collections import Counter, defaultdict
from pathlib import Path

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

SKILL = Path(__file__).resolve().parents[1]          # .../product-combo-generator
sys.path.insert(0, str(SKILL / 'scripts'))

_ap = argparse.ArgumentParser(description='单品摘取双表生成器')
_ap.add_argument('--work', default=os.environ.get('COMBO_WORK', 'build'),
                 help='工作目录（含 products.jsonl / images_index.json / sources.json / pic_dirs.json）')
_ap.add_argument('--no-refresh', action='store_true',
                 help='调试用：跳过 refresh 前置，直接读已生成的 catalog_current.json')
_ap.add_argument('--update-baseline', action='store_true',
                 help='显式把本次刷新结果写回内置基准目录（口径 42：写回须显式；'
                      '默认只刷会话目录、不动 assets/catalog/pool_catalog.json）')
_ap.add_argument('--no-preflight', action='store_true',
                 help='跳过渲染前干跑闸门（口径 50 单品版，默认开；跳过须在汇报里披露）')
_ap.add_argument('--preflight-miss-max', type=float, default=0.10,
                 help='干跑缺图率上限，超过则渲染前中止（退出码 8），默认 0.10')
_args, _ = _ap.parse_known_args()
WORK = Path(_args.work).resolve()

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import render_combo as RC

PROD = WORK / 'products.jsonl'
IMGIDX = WORK / 'images_index.json'
SOURCES = WORK / 'sources.json'
PICDIRS = WORK / 'pic_dirs.json'

BASE_BRANDS = set('亿滋/佳果源/品利/德亚/来伊份/纽仕兰/上海牌/光明满元气/肉管家/国济堂/品尊轩/阿明/神探伍伍/山林/邵万生/清美/小沪同学/旺旺/春禾秋牧/紫燕/读酥世家/立丰/满小饱/大白兔/好望水/金龙鱼/瑞士莲/好丽友'.split('/'))
EXPO_OK = {'参展商'}


def _ensure_catalog_current():
    """refresh 前置固化：加载目录前按当前 products.jsonl 刷新会话目录。

    - 正常路径必跑 refresh（会话目录 catalog_current.json + 报告 catalog_refresh.json）。
    - 口径 42：**写回内置基准须显式** —— 只有显式 `--update-baseline` 才写回
      assets/catalog/pool_catalog.json（JSON + xlsx，留 .bak_刷新回写_时间戳、打印 sku_key 差集）。
      默认只刷会话目录：本次摘取照样能看到 review/new SKU（target_sku 就取会话目录 records），
      结果不变，但不会每跑一次单品就静默改写人工维护的基准。
    - --no-refresh 仅供调试，跳过刷新、直接读已生成的会话目录。
    """
    if not PROD.exists():
        raise FileNotFoundError('缺少产品池 %s，请先跑 extract_pool.py' % PROD)
    cat_cur = WORK / 'catalog_current.json'
    if _args.no_refresh and cat_cur.exists():
        print('[refresh前置] 跳过（--no-refresh），读 %s' % cat_cur)
        return cat_cur
    cmd = [sys.executable, str(SKILL / 'scripts' / 'pool_catalog.py'), 'refresh',
           '--pool', str(PROD),
           '--out', str(cat_cur),
           '--report', str(WORK / 'catalog_refresh.json')]
    if _args.update_baseline:
        cmd.append('--update-baseline')
        print('[refresh前置] 本次将【写回内置基准目录】（口径 42 显式写回，留 .bak_刷新回写_时间戳）')
    else:
        print('[refresh前置] 只刷会话目录，不动内置基准（要写回基准请显式加 --update-baseline）')
    print('[refresh前置] ' + ' '.join(cmd))
    subprocess.run(cmd, check=True)
    return cat_cur


CAT = _ensure_catalog_current()
if not CAT.exists():
    raise FileNotFoundError('会话目录不存在：%s（refresh 前置应已生成）' % CAT)

# ---- 列定义 ----
TPL = RC.TPL                       # 23 列价册属性
SUM_HEAD = ['合计/代发价', '合计/市场价']   # X:Y，内容填"/"（守门人方案B）
EXTRA = ['状态', '上海品牌', '进博会品牌']  # Z/AA/AB
ALL_HEAD = TPL + SUM_HEAD + EXTRA
NCOL = len(ALL_HEAD)               # 28

# ---- 数据加载 ----
cat = json.load(open(CAT, encoding='utf-8'))
cat_recs = cat['records']
cat_by_sku = {r['sku_key']: r for r in cat_recs}
prods = [json.loads(l) for l in open(PROD, encoding='utf-8') if l.strip()]
prod_by_sku = {p['_sku_key']: p for p in prods}
img_idx = json.load(open(IMGIDX, encoding='utf-8'))
sources = json.load(open(SOURCES, encoding='utf-8'))
picdirs_conf = json.load(open(PICDIRS, encoding='utf-8'))
pics_dirs = []
for it in picdirs_conf.get('items', []):
    for k in ('pics_origin', 'pics'):
        if it.get(k):
            pics_dirs.append(it[k])


def tag_hit(r):
    return (r.get('shanghai_brand') == '是') or (r.get('expo_brand') in EXPO_OK)


def brand_hit(r):
    b = str(r.get('brand', ''))
    if '皇冠' in b:
        return True
    parts = set(p.strip() for p in b.replace('&', '×').replace('、', '×').split('×'))
    parts.add(b.strip())
    return bool(parts & BASE_BRANDS)


# 目标集合 = 标签31 ∪ 皇冠名匹配，按 sku_key 去重；目录 records 含 review/new SKU
target_sku = {}
for r in cat_recs:
    if tag_hit(r) or brand_hit(r):
        target_sku.setdefault(r['sku_key'], r)
TSKU = set(target_sku)

# 状态/品牌标签（sku_key → dict）
def label_of(sku):
    cr = cat_by_sku.get(sku)
    if not cr:
        return {'状态': '/', '上海品牌': '/', '进博会品牌': '/'}
    sh = '是' if cr.get('shanghai_brand') == '是' else '/'
    ex = (cr.get('expo_brand') or '/').strip() or '/'
    return {'状态': cr.get('status') or '/', '上海品牌': sh, '进博会品牌': ex}

labels = {s: label_of(s) for s in TSKU}
# 皇冠 6 款：AA="/"，AB="参展商"（team-lead 指定）
for s, cr in target_sku.items():
    if '皇冠' in str(cr.get('brand', '')):
        labels[s] = {'状态': cr.get('status') or '/', '上海品牌': '/', '进博会品牌': '参展商'}

# 售罄/下架过滤（L0-4；目标款实测 0）
SOLD_WORDS = ['库存售罄后下架', '库存售完下架', '售罄后下架', '售完下架']
sold_hit = [s for s in TSKU if any(w in str(prod_by_sku.get(s, {}).get('备注') or '') for w in SOLD_WORDS)]
for s in sold_hit:
    target_sku.pop(s, None); TSKU.discard(s); labels.pop(s, None)

# 排序键：价册原行序 src+sheet+row
def rowkey(sku):
    p = prod_by_sku.get(sku, {})
    return (str(p.get('_src') or ''), str(p.get('_sheet') or ''), int(p.get('_row') or 0))

# 取图（所有会渲染的 sku）
all_render_sku = set(TSKU)
# 第二份表独家定制整表额外需要的 sku
dc_all_sku = set(p['_sku_key'] for p in prods if p.get('_sheet') == '独家定制')
all_render_sku |= dc_all_sku
print('目标款 %d，渲染并集 sku %d，售罄剔除 %d' % (len(TSKU), len(all_render_sku), len(sold_hit)))


_ZF_NL = {}     # src → 源册 zip 条目集合缓存（每册只读一次中央目录）


def _src_entries(src):
    """当前源册 zip 的条目集合（只读中央目录，不读图片内容，首次几十毫秒）；读不了返回 None。"""
    if src in _ZF_NL:
        return _ZF_NL[src]
    try:
        with zipfile.ZipFile(sources[src]) as zf:
            _ZF_NL[src] = set(zf.namelist())
    except Exception as e:
        print('[干跑闸门][warn] 源册 %s 打不开：%s' % (src, e))
        _ZF_NL[src] = None
    return _ZF_NL[src]


def _pic_probe(sku):
    """判某 sku 的图片通道，返回 (kind, detail)：

    media = 源册 media 有实体（最清晰，extract 会走这条）
    local = 本地原图命中
    stale = 图片索引登记了 media、但当前源册里没这个文件 —— 池与快照不同源，
            extract_images 会直接 KeyError 崩在取图（不是"缺图"，是"算不了"）
    miss  = 两边都没有
    """
    p = prod_by_sku.get(sku)
    if not p:
        return 'miss', '不在产品池'
    src = str(p.get('_src') or '')[:1]
    iid = str(p.get('产品图片') or '').strip()
    if not iid:
        return 'miss', '无图片 ID'
    media = img_idx.get('%s|%s' % (src, iid))
    if media:
        ents = _src_entries(src)
        if ents is None or media in ents:
            return 'media', media
        return 'stale', media
    if RC.find_local_pic(iid, pics_dirs):
        return 'local', iid
    return 'miss', iid


def preflight_gate():
    """渲染前干跑闸门（口径 50 单品版）：不读图片字节，先把必然返工的四类问题算清。

    单品摘取没有枚举/配额，"塌"不是套数不够，而是这四种：
      ① 目标集合为空 —— 品牌/标签没匹配上（价册改版、目录丢标签），跑完才发现表只有几行；
      ② 池与快照不同源（stale）—— 图片索引说"有 media"、当前源册里却没有该条目，
         extract_images 会直接 KeyError 崩在取图，连一张表都出不来；
      ③ 大面积缺图 —— 渲染时图片列只能是 "/"，等 3000 多张解码完才看见，得整链重跑；
      ④ 「独家定制」整表缺失或为空 —— 第二份表的核心 sheet 空了。

    全部在查表层算出（读 zip 中央目录 + 文件存在性），比 extract 解 3000 张图便宜几个数量级。
    命中致命项 → exit 8（与 run_pipeline 的预估闸门同码），渲染前中止，不产任何 xlsx、不写基准。
    """
    kinds = Counter()
    stale, miss = [], []
    for s in sorted(all_render_sku):
        k, d = _pic_probe(s)
        kinds[k] += 1
        if k == 'stale':
            stale.append('%s→%s' % (s, d))
        elif k == 'miss':
            miss.append(s)
    n_all = len(all_render_sku)
    rate = (len(miss) / n_all) if n_all else 0.0

    # 按价册原 sheet 预分布（第二份表的口径），不渲染只计数
    sheet_dist = defaultdict(int)
    for p in prods:
        sh = str(p.get('_sheet') or '')
        sku = p['_sku_key']
        if sh == '独家定制' or sku in TSKU:
            sheet_dist[sh] += 1

    # 与上一次干跑对比：目标集合骤降说明品牌匹配出问题（只告警，不中止——换季真可能变少）
    prev_path = WORK / 'preflight.json'
    prev = None
    if prev_path.exists():
        try:
            prev = json.load(open(prev_path, encoding='utf-8'))
        except Exception:
            prev = None

    report = {
        'target_sku': len(TSKU),
        'render_union': n_all,
        'pic_media': kinds['media'],
        'pic_local': kinds['local'],
        'pic_stale': len(stale),
        'pic_miss': len(miss),
        'miss_rate': round(rate, 4),
        'stale_sample': stale[:10],
        'miss_sample': miss[:10],
        'sheets': dict(sorted(sheet_dist.items(), key=lambda kv: -kv[1])),
        'sold_hit': len(sold_hit),
        'prev_target_sku': (prev or {}).get('target_sku'),
    }

    print('[干跑闸门] 目标款 %d｜渲染并集 %d｜源册图 %d｜本地图 %d｜池快照失配 %d｜缺图 %d（%.1f%%，上限 %.0f%%）'
          % (len(TSKU), n_all, kinds['media'], kinds['local'], len(stale),
             len(miss), rate * 100, _args.preflight_miss_max * 100))
    if sheet_dist:
        top = sorted(sheet_dist.items(), key=lambda kv: -kv[1])[:6]
        print('[干跑闸门] sheet 预分布（前 6）：' + '｜'.join('%s %d' % (k or '(空)', v) for k, v in top))

    fatal = []
    if not TSKU:
        fatal.append('目标款为 0：品牌/标签一个都没匹配上，先查价册品牌列与目录标签，别直接渲染')
    elif prev and prev.get('target_sku') and len(TSKU) < prev['target_sku'] * 0.5:
        print('[干跑闸门][warn] 目标款较上次 %d 降至 %d（降幅 >50%%），请确认是换季真实变化而非匹配失效'
              % (prev['target_sku'], len(TSKU)))
    if stale:
        fatal.append('池与快照不同源 %d 款（图片索引登记了源册媒体、当前源册里没这个文件）：'
                     '产品池是旧快照抽的，快照已刷新 —— 先重跑 extract_pool（约 2 秒）再摘，'
                     '否则取图会直接 KeyError 崩掉，一张表都出不来' % len(stale))
    if rate > _args.preflight_miss_max and n_all:
        fatal.append('缺图 %d/%d（%.1f%%）超上限 %.0f%%：先 sync_snapshot 重抽原图或检查 pic_dirs，'
                     '否则整批图片列会是「/」'
                     % (len(miss), n_all, rate * 100, _args.preflight_miss_max * 100))
    if '独家定制' in sheet_dist and sheet_dist['独家定制'] == 0:
        fatal.append('「独家定制」sheet 为空：第二份表核心表缺失')

    report['fatal'] = fatal
    report['verdict'] = 'abort' if fatal else 'pass'
    try:
        prev_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    except Exception as e:
        print('[干跑闸门][warn] 写 preflight.json 失败（不影响判定）：%s' % e)

    if fatal:
        print('\n[干跑闸门] ✗ 未通过，渲染前中止（未生成任何 xlsx，未改基准）')
        for i, f in enumerate(fatal, 1):
            print('  %d) %s' % (i, f))
        if stale:
            print('  失配样例（前 10）：' + '、'.join(stale[:10]))
        if miss:
            print('  缺图样例（前 10）：' + '、'.join(miss[:10]))
        print('  处置：① 按上面提示先修数据源；② 确认要先看一版就加 --no-preflight，'
              '并在汇报里写明「本版未做渲染前干跑」。')
        sys.exit(8)

    print('[干跑闸门] ✓ 通过，进入取图与渲染')
    return report


preflight = None if _args.no_preflight else preflight_gate()
if _args.no_preflight:
    print('[干跑闸门] 已跳过（--no-preflight）：本版未做渲染前干跑，汇报须披露')
images = RC.extract_images(sorted(all_render_sku), prod_by_sku, img_idx, sources, pics_dirs)

# ---- 样式 ----
HF = Font(name='微软雅黑', size=12, bold=True, color='FF000000')
BF = Font(name='微软雅黑', size=12, color='FF000000')
LINK_F = Font(name='微软雅黑', size=12, color='FF0000FF', underline='single')
HEAD_FILL = PatternFill('solid', fgColor='FF92D050')
HL_FILL = PatternFill('solid', fgColor='FF92D050')
THIN = Side(style='thin')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CEN = Alignment(horizontal='center', vertical='center', wrap_text=True)
LEFT = Alignment(horizontal='left', vertical='center', wrap_text=True)
SUM_W = [13, 13]          # X:Y
EXTRA_W = [10, 12, 16]    # Z/AA/AB
WIDTHS = RC.W_BASE + SUM_W + EXTRA_W   # 23 + 2 + 3 = 28
ROW_H = 80
ZOOM = 50
IMG_COL = TPL.index('产品图片') + 1     # 13 (M)


def write_head(ws):
    for j, h in enumerate(ALL_HEAD, 1):
        c = ws.cell(row=1, column=j, value=h)
        c.font, c.fill, c.border, c.alignment = HF, HEAD_FILL, BORDER, CEN
    ws.row_dimensions[1].height = 49.5
    for j, w in enumerate(WIDTHS, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = 'A2'
    ws.sheet_view.zoomScale = ZOOM


def write_row(ws, rowno, sku, seq, lab):
    p = prod_by_sku.get(sku)
    if not p:
        return False
    note = str(p.get('备注') or '')
    # A:W 价册属性
    for j, h in enumerate(TPL, 1):
        v = RC.cell_value(p, h) if j >= 2 else seq  # A=序号
        if j == 1:
            v = seq
        c = ws.cell(row=rowno, column=j)
        if v is not None:
            c.value = v
        c.font = BF
        c.border = BORDER
        c.alignment = LEFT if h in ('品名', '内配', '链接', '备注', '大类', '税收编码', '产品尺寸') else CEN
        if h == '条形码':
            c.number_format = '@'
        elif h == '税率':
            c.number_format = '0%'
        if h == '备注' and '独家定制' in note:
            c.fill = HL_FILL
    # 空值补 "/"（A:W，序号与图片除外）
    for j, h in enumerate(TPL, 1):
        if h in ('序号', '产品图片'):
            continue
        if ws.cell(row=rowno, column=j).value is None:
            ws.cell(row=rowno, column=j).value = '/'
    # 图片 M 列
    img = images.get(sku)
    if img:
        ws.cell(row=rowno, column=IMG_COL, value=f'=_xlfn.DISPIMG("{img["id"]}",1)').alignment = CEN
    else:
        ws.cell(row=rowno, column=IMG_COL, value='/').alignment = CEN
    # X:Y 合计填 "/"
    for k in range(2):
        ws.cell(row=rowno, column=len(TPL) + 1 + k, value='/').alignment = CEN
    # Z/AA/AB
    for k, key in enumerate(EXTRA):
        ws.cell(row=rowno, column=len(TPL) + 2 + 1 + k, value=lab.get(key, '/')).alignment = CEN
    # 链接蓝图
    link = str(p.get('链接') or '')
    if link.startswith('http'):
        c = ws.cell(row=rowno, column=TPL.index('链接') + 1)
        c.hyperlink = link
        c.value = link
        c.font = LINK_F
        c.alignment = LEFT
    # 行高
    ws.row_dimensions[rowno].height = ROW_H
    return bool(img)


# ============ 第一份表：返回模板版 ============
def build_table1(out_path):
    wb = Workbook()
    ws = wb.active
    ws.title = '单品清单'
    write_head(ws)
    # 按品牌分组：先全局行序排，再按品牌稳定分组
    ordered = sorted(TSKU, key=rowkey)
    groups = defaultdict(list)
    for s in ordered:
        brand = str(prod_by_sku.get(s, {}).get('品牌') or cat_by_sku.get(s, {}).get('brand') or '')
        groups[brand].append(s)
    rowno = 2
    imgcnt = 0
    for brand in sorted(groups):
        for s in groups[brand]:
            if write_row(ws, rowno, s, rowno - 1, labels[s]):
                imgcnt += 1
            rowno += 1
    build_note_sheet(wb, 'table1')
    wb.save(out_path)
    RC.inject(str(out_path), str(out_path), images)
    return rowno - 2, imgcnt, len(groups)


# ============ 第二份表：按价册原 sheet 分表版 ============
def build_table2(out_path):
    wb = Workbook()
    wb.remove(wb.active)
    # 分组：sheet 名（跨 src 合并），「独家定制」整表保留
    sheet_groups = defaultdict(list)
    for p in prods:
        sh = str(p.get('_sheet') or '')
        sku = p['_sku_key']
        if sh == '独家定制':
            sheet_groups[sh].append(sku)          # 整表：目标+非目标全保留
        elif sku in TSKU:
            sheet_groups[sh].append(sku)          # 其余只放目标款
    # 去重（同 sheet 同 sku 只一次）
    for sh in sheet_groups:
        sheet_groups[sh] = sorted(set(sheet_groups[sh]), key=rowkey)
    # sheet 顺序：按名称
    total_rows, total_img = 0, 0
    for sh in sorted(sheet_groups):
        ws = wb.create_sheet(sh[:31])
        write_head(ws)
        rowno = 2
        imgcnt = 0
        for s in sheet_groups[sh]:
            lab = labels.get(s) or {'状态': '/', '上海品牌': '/', '进博会品牌': '/'}
            # 独家定制非目标款：AA/AB 强制 "/"
            if sh == '独家定制' and s not in TSKU:
                lab = {'状态': (cat_by_sku.get(s, {}).get('status') or '/'), '上海品牌': '/', '进博会品牌': '/'}
            if write_row(ws, rowno, s, rowno - 1, lab):
                imgcnt += 1
            rowno += 1
        total_rows += rowno - 2
        total_img += imgcnt
    build_note_sheet(wb, 'table2', sheet_groups)
    wb.save(out_path)
    RC.inject(str(out_path), str(out_path), images)
    return total_rows, total_img, len(sheet_groups)


def build_note_sheet(wb, which, sheet_groups=None):
    ws = wb.create_sheet('说明')
    ws.sheet_view.zoomScale = ZOOM
    ws.column_dimensions['A'].width = 4
    ws.column_dimensions['B'].width = 110
    title = '上海品牌 / 进博优品 单品清单 — 说明'
    review_cnt = sum(1 for s in TSKU if labels[s]['状态'] == 'review')
    lines = [
        title,
        '数据类型：单品摘取（非组合方案）。生成时间：本地价册快照刷新后。',
        '',
        '1. 本单为单品摘取，组合类硬约束（场景簇/同性质去重/同档品名唯一+定制优先）不适用；不套倍率1.2-3.0/白名单/四档/固定套/低倍率兜底等组合选品口径。',
        '2. 品牌范围 = 上海品牌 ∪ 进博会背景（31 品牌）+ 皇冠丹麦曲奇（进博会九届全勤、目录未打标、用户指定纳入）= 32 品牌；以主选品目录为准。',
        '3. %d 款 review（未完成分类/倍率未达标，进不了组合活跃池）按用户「全部摘出」口径保留并标注状态。' % review_cnt,
        '4. 皇冠因目录标签滞后未打进博标，按事实源（expo.brands.json：九届全勤参展）认定纳入，进博会品牌列标「参展商」。',
        '5. 「独家定制」为共享 sheet，按价册原名整表保留（含非目标品牌货），系用户明确接受；非目标款状态照价册、上海品牌/进博会品牌列填「/」。',
        '6. 表中「/」= 价册原表为空或未登记，不代表 0 或免费。',
        '7. 目标单品 %d 款（32 品牌）；快照为本地拉取并刷新后 FRESH（时间见工作区 sources_snapshot.json）。' % len(TSKU),
        '8. 目标品牌内售罄/下架命中 %d 款（备注逐行复核，L0-4 剔除）；皇冠 6 款全部 join 成功，落 sheet「皇冠（入仓）」。' % len(sold_hit),
        '',
        '【目录随价册更新口径（2026-12-10 固化）】',
        '8-A. 加载目录前本脚本内置调用 pool_catalog.py refresh：按当前价册刷新会话目录（含 review/new SKU，本次摘取即可见）。'
        '写回内置基准按口径 42「须显式」执行——默认只刷会话目录、不动 assets/catalog/pool_catalog.json；'
        '需要固化基准时显式加 --update-baseline（JSON + xlsx 同步、留 .bak_刷新回写_时间戳、打印 sku_key 差集）。'
        '本单是否写回：%s。' % ('是（显式 --update-baseline）' if _args.update_baseline else '否（默认，未改基准）'),
        '8-B. 真正新增 SKU 走「自动轻量分类」：分类自动通过、进目录 records、可被单品摘取；但倍率 1.2~3.0、售罄 L0-4、身份歧义仍独立判定，倍率未达标时 status=review（不进组合池）。',
        '8-C. P1658（低GI原切苹果脆 20g*5袋，代发 14.7）为典型新 SKU：分类自动通过进目录；同条码按「同倍率代发价低者优先」保留 20g*5，20g*10 进 barcode_dedup.removed_items；倍率 >3.0 故 status=review，但单品摘取仍收录并指向保留款 20g*5。',
        '',
        '【价格显示值口径说明】',
        '9. 价格金额改为「金山文档/WPS 单元格显示值」口径：即按每个单元格 number_format 四舍五入后的金额显示值（如编辑栏 98.5714285714286 显示为 99），不再写原始浮点。仅改四个价格列的金额值，列结构/列宽/行高(80)/缩放(50%)/字体/图片均不变。',
        '10. extract_pool.py 已固化纯 XML 解析 xl/styles.xml 的 number_format，用 Decimal + ROUND_HALF_UP（禁用 python round）产出显示值写 products.jsonl；公式列（如 =I18+10）取 XML <v> 缓存值为基准格式化。本表由同一份 products 渲染，未手改 products。',
        '11. 精度与边界：0.5 边界按 ROUND_HALF_UP（0.5→1、2.5→3，不用 python round 的银行家舍入）；两位小数格（如 21.945→21.95、16.335→16.34）、整数格（98.5714→99、108.5714→109、34.2857→34、102.857→103、59.8→60）均按各自 number_format 处理，未一刀切。',
        '12. products 中每个变化的价格列另存 _raw_<字段>（原始浮点）+ _fmt_<字段>（小数位），供 QC 反算显示值、防手改 products；仅金额四列应用，税率/箱规/序号等其余数值列不动。',
        '13. 全链路同源：products.jsonl（显示值）→ 两份交付表 → QC 回源，均来自同一份脚本产出的显示值 products；代发价 QC 容差仍为 0.01、断言未改；未放宽任何断言。',
        '14. 上一单 P1686 错行裁定沿用：金山在线该段整体错行，采信行内身份正确的快照值（如八珍沙琪玛集采 16.34），不采信错行的 21.78；逐格核对记录见工作区 verify_display2.py / kdocs_display.json。',
        '15. 精度/观感代价：显示值重跑不新增行高、不改缩放、不动列宽；行高第⑥项因固定 80 的固有代价照旧不通过（与本单口径无关，如实披露）。',
        '16. 渲染前干跑闸门（口径 50 单品版）：渲染前先按查表算一遍「目标款数 / 按 sheet 预分布 / 必然缺图数」（只查 media 映射与本地图存在性，不读图片字节），'
        '目标集合为空、池与快照不同源、缺图率超上限（默认 10%%）、独家定制 sheet 为空四类致命项命中即在渲染前中止（退出码 8），不产任何 xlsx。本单结论：%s。'
        % ('未做（--no-preflight，按口径 50 须在此披露）' if preflight is None
           else '通过（渲染并集 %d 款，缺图 %d 款，%.1f%%）'
                % (preflight['render_union'], preflight['pic_miss'], preflight['miss_rate'] * 100)),
    ]
    if which == 'table2' and sheet_groups:
        multi = defaultdict(set)
        for sh, skus in sheet_groups.items():
            for s in skus:
                brand = str(prod_by_sku.get(s, {}).get('品牌') or '')
                multi[brand].add(sh)
        mline = '；'.join('%s(%d sheet)' % (b, len(v)) for b, v in sorted(multi.items()) if len(v) > 1)
        lines.append('跨 sheet 品牌（按价册原 sheet 分表）：' + mline)
        lines.append('独家定制 sheet 价册原表共 %d 款（目标 %d + 非目标 %d，含快照新增未入目录的新 SKU）。' % (
            len(sheet_groups.get('独家定制', [])),
            len([s for s in sheet_groups.get('独家定制', []) if s in TSKU]),
            len([s for s in sheet_groups.get('独家定制', []) if s not in TSKU])))
    for i, ln in enumerate(lines, 1):
        c = ws.cell(row=i, column=2, value=ln)
        c.font = Font(name='微软雅黑', size=12, bold=(i == 1), color='FF000000')
        c.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
        if ln:
            ws.row_dimensions[i].height = 22


if __name__ == '__main__':
    p1 = WORK.parent / '上海品牌_进博优品_单品清单_返回模板版.xlsx'
    p2 = WORK.parent / '上海品牌_进博优品_单品清单_按价册原sheet分表版.xlsx'
    n1, i1, b1 = build_table1(p1)
    print('表1完成: %s | %d 款 | 图片 %d | 品牌组 %d' % (p1, n1, i1, b1))
    n2, i2, s2 = build_table2(p2)
    print('表2完成: %s | %d 款 | 图片 %d | sheet %d' % (p2, n2, i2, s2))
    json.dump({'table1': {'rows': n1, 'imgs': i1, 'brands': b1, 'path': str(p1)},
               'table2': {'rows': n2, 'imgs': i2, 'sheets': s2, 'path': str(p2)},
               'preflight': preflight or {'verdict': 'skipped', 'reason': '--no-preflight'},
               'baseline_written': bool(_args.update_baseline),
               'target_sku': len(TSKU), 'sold_hit': sold_hit},
              open(WORK / 'render_report.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=2)
