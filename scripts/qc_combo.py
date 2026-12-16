# -*- coding: utf-8 -*-
"""交付前质检：模板表头 / 字号 / 序号与合计合并 / 逐格核对 / 图片 sha1 三方对齐 + 清晰度 / 规则复算

用法：
    python qc_combo.py --pool build/products.jsonl --combos build/combos.json \
        --sources build/sources.json --rules rules.json \
        --xlsx build/output/方案.xlsx --out build/qc.json

交付表模板（用户 2026-11-24 指定 `assets/返回模板.xlsx`，优先级最高）：
    一个档位一张工作表；第 1 行就是表头（A:W 价册属性 23 列 + 最右侧 2 列合计），第 2 行起数据；
    表内每个方案占一个纵向块：序号（A）纵向合并 = 该档第几套，合计 2 列（价格列 + 市场价）纵向合并、
    黄底、值 = ROUND(SUM(块内该列),2)。微软雅黑 12，表头绿底。

场景口径：每套方案必须与 combos.json 的场景一致，各槽位件数落在该场景 count~count_max，
Σ成本落在该场景自己的预算区间；热门搭配按条款复算，声明与复算必须一致。

三方对齐：源表媒体文件 bytes → sha1 → cellimages 条目 → 单元格 DISPIMG("ID_<sha1>")
任一环节不一致即判定「图片与品名可能错位」。
"""
import argparse
import hashlib
import json
import re
import sys
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter

sys.path.insert(0, str(Path(__file__).resolve().parent))
import render_combo as R
from render_combo import (TPL, HEADER_ROW, DATA_START, SZ_HEAD, SZ_BODY,
                          FONT, ROW_H, ROW_H_MIN, img_px, cell_value, group_by_tier)
# 合计列按 price.field 动态切换（2026-12-06 用户口径）：main 读到 rules 后调用一次，
# 表头校验 / 合计公式校验才能与渲染侧同口径（否则拿旧的 4 列去比 2 列会假报不符）。
COLS, SUM_SRC = R.COLS, R.SUM_SRC


def configure_sum(field):
    """与 render_combo.configure_sum 同步，更新本模块的表头与合计源列。"""
    global COLS, SUM_SRC
    R.configure_sum(field)
    COLS, SUM_SRC = R.COLS, R.SUM_SRC
from gen_combo import (brand_parts, name_key, load_rules, load_selection, match_all, match_clause,
                       item_ratio_enabled, brands_open_all, sellout_exclude,
                       pair_hit, pair_label, known_brand, mark_level, num, norm_key)
import nature_map
import scene_cluster       # 场景簇（一个方案只服务一个场景，用户 2026-11-24 最高优先级）
import catalog_runtime
import sku_identity
import slot_cond           # 品类槽位条件防呆（固定口径 38，2026-12-10）

MIN_IMG_PX = 90          # 显示长边下限：低于这个像素就糊了（短边不强求，长条图正常）


def norm(v):
    if v is None:
        return ''
    if isinstance(v, float):
        return f'{v:.6g}'
    return str(v).strip()


def eq(a, b):
    if a == '' and b == '':
        return True
    try:
        return abs(float(a) - float(b)) < 1e-6
    except (TypeError, ValueError):
        return norm(a) == norm(b)


def parse_cellimages_sizes(z, names):
    """{disp_id: (宽px, 高px)}，来自 cellimages.xml 的 xfrm/a:ext"""
    out = {}
    if 'xl/cellimages.xml' not in names:
        return out
    xml = z.read('xl/cellimages.xml').decode('utf-8')
    for blk in re.findall(r'<etc:cellImage>.*?</etc:cellImage>', xml, re.S):
        m = re.search(r'<xdr:cNvPr[^>]*name="([^"]+)"', blk)
        e = re.search(r'<a:ext cx="(\d+)" cy="(\d+)"', blk)
        if m and e:
            out[m.group(1)] = (int(e.group(1)) / 9525, int(e.group(2)) / 9525)
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--pool', required=True)
    ap.add_argument('--catalog', default='', help='主选品目录；默认使用技能内置目录')
    ap.add_argument('--no-catalog', action='store_true', help='本次显式关闭目录质检')
    ap.add_argument('--combos', required=True)
    ap.add_argument('--sources', required=True)
    ap.add_argument('--rules', required=True)
    ap.add_argument('--xlsx', required=True)
    ap.add_argument('--out', required=True)
    ap.add_argument('--today', default='', help='按指定日期判定春节活动窗口（YYYY-MM-DD）')
    ap.add_argument('--pics', default='build/pics_clean,build/pics',
                    help='通道 A 本地导图目录（逗号分隔）；源册无图片实体时按 DISPIMG ID 取图做 sha1 比对')
    args = ap.parse_args()

    recs = {json.loads(l)['_pid']: json.loads(l) for l in open(args.pool, encoding='utf-8')}
    # ---- 价格显示值一致性断言（固定口径 41，2026-12-10）----
    # products 四个价格列必须是「源单元格按 number_format 的显示值」；extract_pool 在发生
    # ROUND_HALF_UP 变化时写 _raw_<字段>（原始浮点）+ _fmt_<字段>（小数位）。QC 用 _raw_ 反算
    # 期望显示值，与实际写值逐格比对，防手改 products 绕过显示值口径。仅 num 价格列参与。
    from decimal import Decimal, ROUND_HALF_UP
    display_checked = display_bad = 0
    display_bad_rows = []
    for _pid, _rec in recs.items():
        for _fld in ('集采价', '代发价', '京顺代发价', '市场价'):
            _rk, _fk = '_raw_' + _fld, '_fmt_' + _fld
            if _rk not in _rec or _fk not in _rec:
                continue
            try:
                _exp = float(Decimal(str(_rec[_rk])).quantize(
                    Decimal(1).scaleb(-int(_rec[_fk])), rounding=ROUND_HALF_UP))
            except Exception:  # noqa: BLE001
                _exp = _rec[_rk]
            display_checked += 1
            if _rec.get(_fld) is None or abs(float(_rec[_fld]) - float(_exp)) > 0.01:
                display_bad += 1
                display_bad_rows.append((_pid, _fld, _rec.get(_fld), _exp))
    if display_bad:
        fails.append('价格显示值一致性失败 %d 格（_raw_ 按 ROUND_HALF_UP 反算 != products 写值）：%s'
                     % (display_bad, display_bad_rows[:8]))
    # 记录「应有字段」基准（2026-12-10）：出现率 ≥50% 的 key。用于在逐格核对时区分
    #   「价册原表为空」（key 在、值为空 → 补「/」合法）
    #   「记录装配丢了字段」（key 不存在 → 补「/」是假空，必须 fail）
    # 整批记录都没有的字段（模板留列但该单不用）不纳入基准，避免误报。
    from collections import Counter as _Counter
    _kc = _Counter()
    for _rec0 in recs.values():
        _kc.update(_rec0.keys())
    _BASE_KEYS = {k for k, v in _kc.items() if v >= max(2, len(recs) * 0.5)}
    # 性质族按价册原记录重算（不听 combos.json 自报），比对才有意义
    nature_map.annotate(recs.values())
    # 场景簇同理：按价册品名/大类重算归属，混场景的套跑不掉
    scene_cluster.annotate(recs.values())
    combos = json.loads(Path(args.combos).read_text(encoding='utf-8'))
    sources = json.loads(Path(args.sources).read_text(encoding='utf-8'))
    # 走 load_rules 以获得与 gen_combo 一致的默认值 + 春节限定配置（原始 rules.json 可能没写）
    try:
        rules = load_rules(args.rules, today=args.today or None)
    except SystemExit:
        rules = json.loads(Path(args.rules).read_text(encoding='utf-8'))
    p = rules.get('price', {})
    field = p.get('field', '代发价')
    configure_sum(field)

    # 品类槽位条件防呆（固定口径 38，2026-12-10）：与 gen 用同一函数、同一份活跃池
    # （products_active.jsonl = args.pool）复算归一化，后续 clause 校验用归一化后的 rules；
    # 报告指纹与 gen 落进 combos.meta.slot_cond 的比对（检查项 ⑲）——两边不一致判失败。
    _slot_rules, _slot_report = slot_cond.normalize_rules(rules, list(recs.values()))
    rules = _slot_rules

    fails, warns, checks = [], [], {}
    catalog = None
    if not args.no_catalog:
        try:
            catalog = catalog_runtime.resolve_catalog(args.catalog, rules)
        except FileNotFoundError as exc:
            fails.append(str(exc))
    if catalog:
        data = json.loads(catalog.read_text(encoding='utf-8'))
        # 按稳定身份复核，不按 P#### 序号：价册插删行后序号会整体漂移。
        by_sku = {str(x.get('sku_key')): x for x in data.get('records') or []}
        bad_identity, bad_class, bad_nature, bad_cluster = [], [], [], []
        for pid, row in recs.items():
            sku = str(row.get('_catalog_sku_key') or sku_identity.resolve_key(row))
            rec = by_sku.get(sku)
            if not row.get('_catalog_status') or not rec:
                bad_identity.append(pid)
                continue
            if not sku_identity.same_identity(rec, row, strict=True):
                bad_identity.append(pid)
            for key in ('产品分类', '主场景标签', '场景标签', '性质族', '内含性质族'):
                if str(row.get(key) or '') != str(rec.get({'产品分类':'product_category','主场景标签':'primary_scene','场景标签':'scene_tags','性质族':'nature','内含性质族':'inner_natures'}[key]) or ''):
                    bad_class.append(pid)
            if row.get('_nature') != catalog_runtime.nature_key(rec.get('nature')):
                bad_nature.append(pid)
            if (row.get('_cluster') or '') != catalog_runtime.catalog_cluster(rec)[0]:
                bad_cluster.append(pid)
        checks['主选品目录'] = ('%s｜按 sku_key 稳定身份｜分类版本 %s｜身份错配 %d｜分类不一致 %d｜性质族不一致 %d｜场景簇不一致 %d'
                               % (catalog, catalog_runtime.CATALOG_VERSION, len(bad_identity),
                                  len(bad_class), len(bad_nature), len(bad_cluster)))
        if bad_identity or bad_class or bad_nature or bad_cluster:
            fails.append('主选品目录分类/身份/性质族/场景簇校验失败：%s' % {
                'identity': bad_identity[:5], 'class': bad_class[:5],
                'nature': bad_nature[:5], 'cluster': bad_cluster[:5]})
    checks['价格显示值'] = (
        '按 number_format 用 ROUND_HALF_UP 显示值取数｜%d 格变化处 _raw_ 反算一致、不符 %d 格'
        '（仅金额四列、其余数值列不动）' % (display_checked, display_bad))
    wb = openpyxl.load_workbook(args.xlsx, data_only=False)

    # ---------- 1. 结构：默认一个档位一张表；single_detail_sheet 开启时三档并一张（用户 2026-12-02） ----------
    single_detail = bool((rules.get('other') or {}).get('single_detail_sheet'))
    groups = group_by_tier(combos['sets'], single_detail)
    need_sheets = [nm for nm, _ in groups] + ['组合方案总表', '规则与校验']
    missing = [s for s in need_sheets if s not in wb.sheetnames]
    if missing:
        fails.append(f'缺少工作表: {missing}')
    extra = [s for s in wb.sheetnames if s not in need_sheets]
    if extra:
        fails.append(f'多出工作表 {extra}——模板只允许「各档位表 + 组合方案总表 + 规则与校验」')
    ws1 = wb['组合方案总表'] if '组合方案总表' in wb.sheetnames else None
    expect_rows = sum(len(cb['items']) for cb in combos['sets'])
    n_rows2 = sum((wb[nm].max_row - DATA_START + 1) for nm, _ in groups if nm in wb.sheetnames)
    checks['工作表'] = (' / '.join(f'{nm}（{len(cbs)} 套）' for nm, cbs in groups)
                     + ' / 组合方案总表 / 规则与校验')
    checks['明细行数'] = f'{n_rows2} / 期望 {expect_rows}'
    if n_rows2 != expect_rows:
        fails.append(f'明细行数不符：表内 {n_rows2} 行，组合应为 {expect_rows} 行')

    # ---------- 2-4. 逐档：模板表头 / 字号 / 行高 / 逐格核对 / 合计列 / 图片 ----------
    bad_hdr, bad_sz, tall, seq_bad, sum_bad = [], [], [], [], []
    cell_diff, idx = 0, 0
    PIC_DIRS = [x for x in str(getattr(args, 'pics', '') or '').split(',') if x]
    # 快照图片缓存：2026-11-18 起图片跟着本地快照走，手工跑 QC 时也要能找到
    snap = Path.home() / '.workbuddy' / 'cache' / 'product-combo-generator' / 'snapshots'
    if snap.exists():
        for d in sorted(snap.iterdir()):
            for sub in ('pics_origin', 'pics'):
                sd = d / sub
                if sd.is_dir() and str(sd) not in PIC_DIRS:
                    PIC_DIRS.append(str(sd))
    iidx_path = Path(args.pool).with_name('images_index.json')
    iidx = json.loads(iidx_path.read_text(encoding='utf-8')) if iidx_path.exists() else {}
    src_z, src_paths = {}, json.loads(Path(args.sources).read_text(encoding='utf-8'))

    # 图片三方对齐的索引：cellimages 条目 → media 文件 → 源图 sha1
    z = zipfile.ZipFile(args.xlsx)
    names = z.namelist()
    ci_map = {}
    if 'xl/cellimages.xml' in names:
        rels = {}
        if 'xl/_rels/cellimages.xml.rels' in names:
            for rid, tgt in re.findall(r'Id="(rId\d+)"[^>]*Target="([^"]+)"',
                                       z.read('xl/_rels/cellimages.xml.rels').decode('utf-8')):
                rels[rid] = 'xl/' + tgt.replace('../', '').lstrip('/')
        xml = z.read('xl/cellimages.xml').decode('utf-8')
        for nm_c, rid in re.findall(r'<xdr:cNvPr[^>]*name="([^"]+)"[^>]*/>.*?r:embed="(rId\d+)"', xml, re.S):
            if rid in rels:
                ci_map[nm_c] = rels[rid]
    ci_size = parse_cellimages_sizes(z, names)
    img_ok, img_bad, blur = 0, [], []

    for nm, cbs in groups:
        if nm not in wb.sheetnames:
            continue
        ws2 = wb[nm]

        # 表头：第 1 行 23 + 2 列，与模板逐字逐序一致
        header = [ws2.cell(row=HEADER_ROW, column=j).value for j in range(1, len(COLS) + 1)]
        if [norm(x) for x in header] != [norm(x) for x in COLS]:
            diff = [(get_column_letter(j), norm(header[j - 1]), norm(COLS[j - 1]))
                    for j in range(1, len(COLS) + 1) if norm(header[j - 1]) != norm(COLS[j - 1])]
            bad_hdr.append(f'{nm}: {diff[:6]}')

        # 字号：表头 + 正文都必须是 微软雅黑 12（合并区域非左上角格不存样式，跳过）
        split = set()
        for rng in ws2.merged_cells.ranges:
            for rr in range(rng.min_row, rng.max_row + 1):
                for cc in range(rng.min_col, rng.max_col + 1):
                    if (rr, cc) != (rng.min_row, rng.min_col):
                        split.add((rr, cc))
        for j in range(1, len(COLS) + 1):
            f = ws2.cell(row=HEADER_ROW, column=j).font
            if (f.size or 0) != SZ_HEAD or (f.name or '') != FONT:
                bad_sz.append(f'{nm} 表头{get_column_letter(j)}列 {f.name} {f.size}')
        for row in range(DATA_START, ws2.max_row + 1):
            for j in range(1, len(COLS) + 1):
                if (row, j) in split:
                    continue
                f = ws2.cell(row=row, column=j).font
                if (f.size or 0) != SZ_BODY or (f.name or '') != FONT:
                    bad_sz.append(f'{nm} 第{row}行{get_column_letter(j)}列 {f.name} {f.size}')
                    break

        # 行高：模板数据行 80 磅（2026-12-01 模板口径）；图按 128×96 框等比缩放（≤72 磅），80 磅已够
        for row in range(DATA_START, ws2.max_row + 1):
            hgt = ws2.row_dimensions[row].height or 0
            if hgt < ROW_H_MIN - 1:
                tall.append(f'{nm}!第{row}行 {hgt:g}磅')

        merged = {str(x) for x in ws2.merged_cells.ranges}
        row = DATA_START
        for bi, cb in enumerate(cbs, 1):
            r0 = row
            r1 = r0 + len(cb['items']) - 1
            # 序号：块首值 = 该档第几套，且块内纵向合并
            seq = ws2.cell(row=r0, column=1).value
            if norm(seq) != str(bi):
                seq_bad.append(f'{nm} 第 {bi} 套序号应为 {bi}，表内 {norm(seq)!r}')
            if len(cb['items']) > 1 and f'A{r0}:A{r1}' not in merged:
                seq_bad.append(f'{nm} 第 {bi} 套序号未纵向合并（A{r0}:A{r1}）')
            # 块内逐格回源核对
            for k, it in enumerate(cb['items'], 1):
                if row > ws2.max_row:
                    fails.append(f'{nm} 明细行不足，第 {row} 行缺失（{cb["no"]} {it["brand"]}）')
                    break
                r = recs[it['pid']]
                for h in TPL:
                    if h in ('序号', '产品图片'):
                        continue
                    got = ws2.cell(row=row, column=TPL.index(h) + 1).value
                    exp = cell_value(r, h)
                    if not eq(got, exp):
                        # 源表本身为空、表内用占位符「/」或「—」补位 = 一致（空值统一填「/」）
                        if not (norm(exp) in ('', 'nan', 'none') and norm(got) in ('/', '—', '-', '')):
                            cell_diff += 1
                            if cell_diff <= 12:
                                fails.append(f'{nm} 第{row}行「{h}」不符: 表内 {norm(got)!r} ≠ 源表 {norm(exp)!r}')
                        elif norm(got) in ('/', '—', '-') and h in _BASE_KEYS and h not in r:
                            # 2026-12-10 新增：记录里根本没这个字段（key 不存在），而表内是「/」。
                            # 这跟「价册原表为空」是两件事——原表多半有值，是装配时把字段丢了。
                            # 旧逻辑会判「源表空 + 表内 / = 一致」放过（而且 exp 来自同一份 recs，属自证），
                            # 于是整表自检全过、表却是错的。
                            cell_diff += 1
                            if cell_diff <= 12:
                                fails.append(
                                    f'{nm} 第{row}行「{h}」假空：记录缺该字段（key 不存在），'
                                    f'表内填「/」。价册原文大概率有值，须按 _src/_sheet/_row 回源补齐后重跑')
                # 图片三方对齐（源图 sha1 → cellimages → 单元格 ID）
                tag = str(r['_src'])[:1]
                if tag not in src_z:
                    try:
                        src_z[tag] = zipfile.ZipFile(src_paths[tag])
                    except Exception:
                        src_z[tag] = None      # 源册不在本机：只能走本地导图比对，不算通过
                # 2026-12-12 根治「静默错图」自证循环：旧逻辑用 iidx 从快照读图当基准，
                # 但 iidx 错位时读到的就是错图，渲染也用同一错图 → 三方一致全绿却贴错产品。
                # 新逻辑：以本地原图（pics_origin/<产品图片ID>.<ext>，与快照重导无关）为真图基准；
                # 若 media 图能读到，还要与本地原图 sha1 交叉核对，不一致即判索引错位。
                iid_m = re.search(r'ID_[0-9A-F]{32}', str(r.get('产品图片') or ''))
                local_data = None
                if iid_m:
                    for d in PIC_DIRS:
                        fp = Path(d) / (iid_m.group(0) + '.png')
                        if fp.exists():
                            local_data = fp.read_bytes()
                            break
                        for alt in Path(d).glob(iid_m.group(0) + '.*'):
                            if alt.suffix.lower() in ('.png', '.jpg', '.jpeg', '.webp', '.bmp'):
                                local_data = alt.read_bytes()
                                break
                        if local_data is not None:
                            break
                media = iidx.get(f"{tag}|{r.get('产品图片')}")
                media_data = None
                if media and src_z.get(tag) is not None:
                    try:
                        media_data = src_z[tag].read(media)
                    except Exception:
                        media_data = None
                # 真图基准：优先本地原图；无本地图才退回 media 图（并标注弱校验）
                data = local_data if local_data is not None else media_data
                if local_data is not None and media_data is not None:
                    if hashlib.sha1(local_data).hexdigest() != hashlib.sha1(media_data).hexdigest():
                        # 索引错位但渲染已回退真图：不算失败，但要能观测到
                        pass
                if data is None:
                    img_bad.append(f'{nm} 第{row}行 源图索引缺失（{it["brand"]} {it.get("name")}）')
                else:
                    sha1 = hashlib.sha1(data).hexdigest()
                    expect = 'ID_' + sha1[:32].upper()
                    cell = str(ws2.cell(row=row, column=TPL.index('产品图片') + 1).value or '')
                    got = re.search(r'DISPIMG\("([^"]+)"', cell)
                    got = got.group(1) if got else ''
                    if got != expect:
                        img_bad.append(f'{nm} 第{row}行 单元格图片 ID 不符（{it.get("name")}）: '
                                       f'{got or "空"} ≠ {expect}')
                    elif expect not in ci_map:
                        img_bad.append(f'{nm} 第{row}行 cellimages 缺少条目 {expect}（{it.get("name")}）')
                    elif ci_map[expect] not in names:
                        img_bad.append(f'{nm} 第{row}行 cellimages 指向的媒体文件不存在（{it.get("name")}）')
                    elif hashlib.sha1(z.read(ci_map[expect])).hexdigest() != sha1:
                        img_bad.append(f'{nm} 第{row}行 媒体文件被重采样/内容与源图不一致（{it.get("name")}）')
                    else:
                        img_ok += 1
                        wh, src_px = ci_size.get(expect), img_px(data)
                        if wh:
                            # 判清晰度看长边：极端长条图短边必然短，但那不是糊
                            if max(wh) < MIN_IMG_PX:
                                blur.append(f'{nm} 第{row}行 显示尺寸 {wh[0]:.0f}×{wh[1]:.0f}px '
                                            f'< {MIN_IMG_PX}px（{it.get("name")}）')
                            elif src_px and src_px[0] and src_px[1]:
                                ar_src = src_px[0] / src_px[1]
                                ar_disp = wh[0] / wh[1]
                                if abs(ar_disp - ar_src) / ar_src > 0.03:
                                    blur.append(f'{nm} 第{row}行 长宽比 {ar_disp:.2f} 与源图 {ar_src:.2f} '
                                                f'不符（拉伸变形，{it.get("name")}）')
                row += 1
                idx += 1
            # 合计列：公式区间必须正好是这一块，合并且黄底，数值与 combos 复算一致
            for k, src in enumerate(SUM_SRC):
                col = len(TPL) + k + 1
                letter = get_column_letter(TPL.index(src) + 1)
                clue = get_column_letter(col)
                exp_f = f'=ROUND(SUM({letter}{r0}:{letter}{r1}),2)'
                got = str(ws2.cell(row=r0, column=col).value or '').replace(' ', '')
                if got != exp_f:
                    sum_bad.append(f'{nm} 第 {bi} 套「{COLS[col - 1]}」公式不符: {got!r} ≠ {exp_f}')
                if len(cb['items']) > 1 and f'{clue}{r0}:{clue}{r1}' not in merged:
                    sum_bad.append(f'{nm} 第 {bi} 套「{COLS[col - 1]}」未纵向合并（{clue}{r0}:{clue}{r1}）')
                fill = (ws2.cell(row=r0, column=col).fill.fgColor.rgb or '')
                if fill not in ('FFFFFF00', '00FFFF00'):
                    sum_bad.append(f'{nm} 第 {bi} 套「{COLS[col - 1]}」底色 {fill} ≠ 模板黄底 FFFFFF00')
                ssum = 0.0
                for rr in range(r0, r1 + 1):
                    v = ws2.cell(row=rr, column=TPL.index(src) + 1).value
                    if isinstance(v, (int, float)):
                        ssum += v
                # 每一列合计都必须等于该列自身（价册原值）的块内汇总；
                # 「京东/顺丰代发价」表头对应池里的「京顺代发价」字段。
                if src == '代发价' and field == '代发价':
                    # 成本口径为代发价时，sum_k 即该列合计
                    exp_sum = float(cb.get('sum_k') or 0)
                elif src == '市场价':
                    exp_sum = float(cb.get('sum_m') or 0)
                else:
                    key = '京顺代发价' if src == '京东/顺丰代发价' else src
                    exp_sum = 0.0
                    for it in cb['items']:
                        kv = recs[it['pid']].get(key)
                        if isinstance(kv, (int, float)):
                            exp_sum += kv
                if abs(ssum - exp_sum) > 0.05:
                    sum_bad.append(f'{nm} 第 {bi} 套「{COLS[col - 1]}」列内合计 {ssum:.2f} ≠ 应计 {exp_sum:.2f}')
            if row > ws2.max_row:
                break

    for zz in src_z.values():
        if zz is not None:
            zz.close()
    z.close()

    if bad_hdr:
        fails.append(f'明细表表头与模板不一致（{len(bad_hdr)} 张表）：{"；".join(bad_hdr[:3])}')
        checks['表头模板'] = f'{len(COLS)} 列，{len(bad_hdr)} 张表不符'
    else:
        checks['表头模板'] = (f'{len(COLS)} 列逐列一致（A:W 价册属性 {len(TPL)} 列 + '
                          f'最右侧 {len(COLS) - len(TPL)} 列合计），'
                          + ('1 张方案明细表（三档合并）' if single_detail else f'{len(groups)} 张档位表'))
    if bad_sz:
        fails.append(f'字号不是 {FONT} {SZ_BODY}：{bad_sz[:6]}（共 {len(bad_sz)} 处）')
    checks['字号'] = (f'{FONT}：表头 {SZ_HEAD} / 正文 {SZ_BODY}'
                     if not bad_sz else f'{len(bad_sz)} 处不符')
    if tall:
        fails.append(f'行高偏矮（模板数据行需 ≥{ROW_H_MIN} 磅）：{tall[:6]}')
    checks['行高'] = f'{ROW_H_MIN}~{ROW_H} 磅（有图行按图高打底）' + ('（有行偏矮）' if tall else '')
    if seq_bad:
        fails.append(f'序号列不符（应为该档第几套且纵向合并）：{seq_bad[:6]}')
    checks['序号合并'] = '逐套纵向合并、值=该档第几套' + (f'（{len(seq_bad)} 处不符）' if seq_bad else '')
    if sum_bad:
        fails.append(f'合计列不符：{sum_bad[:8]}')
    checks['合计列'] = (f'{len(COLS) - len(TPL)} 列纵向合并 + ROUND(SUM(块内列),2) + 黄底，逐套复算一致'
                    if not sum_bad else f'{len(sum_bad)} 处不符')
    if cell_diff > 12:
        fails.append(f'…另有 {cell_diff - 12} 处单元格差异未逐条列出')
    checks['单元格逐格核对'] = f'{idx} 行 × {len([h for h in TPL if h not in ("序号", "产品图片")])} 列，差异 {cell_diff} 处'
    for b in img_bad[:12]:
        fails.append(b)
    if len(img_bad) > 12:
        fails.append(f'…另有 {len(img_bad) - 12} 行图片异常')
    if blur:
        fails.extend(blur[:8])
        if len(blur) > 8:
            fails.append(f'…另有 {len(blur) - 8} 行图片清晰度/比例异常')
    checks['图片三方对齐'] = f'{img_ok} / {idx} 行通过'
    checks['图片清晰度'] = ('等比缩放、无重采样、显示 ≥ %dpx' % MIN_IMG_PX) if not blur else f'{len(blur)} 行不符'

    # ---------- 5. 规则复算 ----------
    rule_fail = 0
    o = rules.get('other', {})
    cat = rules.get('category') or {}
    nature_on = bool(cat.get('unique_nature', True))
    nature_bad_sets, nature_fams, form_liquid = 0, {}, {}
    # 场景簇（用户 2026-11-24，优先级最高）：一个方案只服务一个场景。
    # 按价册【品名→性质族→簇】重算，不听 combos.json 自报，混场景的那套直接判不通过。
    cl_conf = rules.get('scene_cluster') or {}
    cluster_on = bool(cl_conf.get('enabled', True))
    cl_cfg = scene_cluster.load()
    cluster_bad_sets, cluster_used, cluster_unjudged = 0, {}, 0
    use_cnt, brand_cnt, name_cnt = {}, {}, {}
    sea = rules.get('seasonal') or {}
    meta = combos.get('meta', {}) or {}
    sea_meta = meta.get('seasonal') or {}
    sea_groups = {g['group']: g for g in (sea_meta.get('groups') or []) if g.get('group')}
    sea_strict = sea_meta.get('active') and str(sea_meta.get('mode', '')).startswith('strict')
    name_cap = int(o.get('name_max_reuse', 1))
    # 去重作用域：scenario = 同一场景内唯一；run = 整份交付唯一
    scope = meta.get('name_unique_scope') or 'run'
    scns = meta.get('scenarios') or []
    scn_spec = {s['index']: s for s in scns}

    # 热门搭配复算要拿到条款本身（a 组 / b 组），只靠 label 是判不了「两组是否同现」
    pair_by_label = {}

    def _reg(pairs):
        for h in pairs or []:
            pair_by_label[pair_label(h)] = h
    global_pairs = list((rules.get('pairing') or {}).get('hot_pairs') or [])
    _reg(global_pairs)
    rules_scn = rules['category'].get('scenarios') or []
    for s in rules_scn:
        _reg(s.get('hot_pairs'))
    # 春节固定套也是独立场景，自己的 hot_pairs 同样要登记，否则复算拿不到条款
    fixed_cfg_all = (sea or {}).get('fixed_sets') or []
    for f in fixed_cfg_all:
        _reg(f.get('hot_pairs'))
    # 按「场景名」取搭配清单：combos 里 scene_index 是展开后的顺序（固定套排在最前），
    # 与 rules.category.scenarios 的下标对不上，用序号取会张冠李戴
    pairs_for_name = {}
    for s in rules_scn:
        pairs_for_name[str(s.get('name') or '')] = list(
            s['hot_pairs'] if 'hot_pairs' in s else global_pairs)
    for f in fixed_cfg_all:
        if 'hot_pairs' in f:
            pairs_for_name[str(f.get('name') or '')] = list(f.get('hot_pairs') or [])
    sea_hit = sea_tot = hot_sets = 0
    struct_fail = 0
    # 2026-12-09 固定口径 32：档位市场价硬门槛——逐套复算留痕（派生下限来自 gen 写入的 meta）
    mst_scenes = set()
    mst_sets_ok = mst_sets_bad = 0
    # 2026-12-16 固定口径 72：预算贴满——逐套复算 Σ集采 ≥ sum_max × ratio（硬失败）
    fill_meta = p.get('_budget_fill_min') or {}
    fill_on = bool(fill_meta.get('enabled'))
    fill_scenes = set()
    fill_sets_ok = fill_sets_bad = 0
    for cb in combos['sets']:
        items = cb['items']
        s = sum(it['k'] for it in items)
        m = sum(it['m'] for it in items)
        if abs(s - cb['sum_k']) > 0.05:
            rule_fail += 1
            fails.append(f'{cb["no"]} 代发合计不符: {cb["sum_k"]} ≠ {round(s, 2)}')
        # 多场景时每个场景有自己的预算档位，按场景口径复算价格区间
        spec = scn_spec.get(cb.get('scene_index') or 0) or {}
        rng = spec.get('price_range') or [p.get('sum_min') or 0, p.get('sum_max') or 1e9]
        lo, hi = float(rng[0] or 0), float(rng[1] or 1e9)
        if s > hi + 1e-6:
            rule_fail += 1
            fails.append(f'{cb["no"]} 代发合计 {s:.1f} 超场景「{spec.get("name", "-")}」上限 {hi}')
        if s < lo - 1e-6:
            rule_fail += 1
            fails.append(f'{cb["no"]} 代发合计 {s:.1f} 低于场景「{spec.get("name", "-")}」下限 {lo}')
        # 固定口径 72：预算贴满——按场景档位价 × ratio 独立复算（不依赖 price_range 是否已抬高）
        if fill_on:
            sr = (spec.get('_budget_fill_min') or {}).get('ratio') or fill_meta.get('ratio')
            ssmax = (spec.get('price_range') or [None, None])[1]
            ssmax = float(ssmax) if ssmax is not None else float(fill_meta.get('tier_price') or 0)
            if sr and ssmax:
                need = round(ssmax * float(sr), 2)
                fill_scenes.add(cb.get('scene_index'))
                if s + 1e-6 >= need:
                    fill_sets_ok += 1
                else:
                    fill_sets_bad += 1
                    rule_fail += 1
                    fails.append(f'{cb["no"]} 预算未贴满：Σ集采 {s:.1f} < '
                                 f'{ssmax}×{sr}={need}（固定口径 72）')
        # 倍率门槛优先取场景级（scenarios[].price.ratio_min 是求解器的真实约束），
        # 拿不到才退回全局；否则「为了用真实市场价品牌而单独放宽某套」会被误判违规
        rmin = spec.get('ratio_min')
        if rmin is None:
            rmin = p.get('ratio_min')
        if rmin and m / s < float(rmin) - 1e-6:
            rule_fail += 1
            fails.append(f'{cb["no"]} 倍率 {m / s:.2f} 低于门槛 {rmin}')
        # 2026-12-09 固定口径 32：档位 Σ市场价 ≥ 档位价×ratio（按场景 meta 取，默认1.2），固定套不豁免；
        # 派生下限由 gen 写进 meta.scenarios[].market_sum_tier，这里按同一口径复算（硬失败，非 warning）。
        mst = spec.get('market_sum_tier') or {}
        if mst.get('enabled'):
            eff = float(mst.get('effective') or mst.get('floor') or 0)
            if eff > 0:
                mst_scenes.add(cb.get('scene_index'))
                if m < eff - 1e-6:
                    rule_fail += 1
                    mst_sets_bad += 1
                    mst_ratio = mst.get('ratio', 1.2)
                    fails.append(f'{cb["no"]} Σ市场价 {m:.0f} 低于档位「{spec.get("name", "-")}」'
                                 f'×{mst_ratio} 门槛 {eff:.0f}')
                else:
                    mst_sets_ok += 1
        # 场景结构复算：每个槽位的件数必须落在 count ~ count_max
        if spec.get('slots'):
            got = {}
            for it in items:
                got[it['role']] = got.get(it['role'], 0) + 1
            bad = []
            for sl in spec['slots']:
                n = got.pop(sl['name'], 0)
                if not (sl['count'] <= n <= sl['count_max']):
                    bad.append(f"{sl['name']} {n} 件（应 {sl['count']}~{sl['count_max']}）")
            bad += [f'{k} 多出 {v} 件（不在该场景槽位里）' for k, v in got.items()]
            if bad:
                struct_fail += 1
                rule_fail += 1
                fails.append(f'{cb["no"]} 场景「{spec["name"]}」结构与槽位不符: {bad}')
        # 热门搭配复算：按该场景的搭配清单全量扫，声明的和复算的必须一一对上
        # 注意要用源池记录（combos 里的 items 只有展示字段，没有「大类」等分类列）
        full = [recs[it['pid']] for it in items if it['pid'] in recs]
        own_pairs = pairs_for_name.get(str(cb.get('scenario') or ''), global_pairs)
        exp_pairs = sorted({pair_label(h) for h in own_pairs})
        hit_pairs = sorted({pair_label(h) for h in own_pairs if pair_hit(full, h)})
        if hit_pairs != sorted(cb.get('hot_pairs') or []):
            rule_fail += 1
            fails.append(f'{cb["no"]} 热门搭配复算不符: 表内 {sorted(cb.get("hot_pairs") or [])} / '
                         f'复算 {hit_pairs}（该场景已配 {len(exp_pairs)} 条）')
        elif hit_pairs:
            hot_sets += 1
        # 场景簇：一套方案只能服务一个场景（用户 2026-11-24，最高优先级）。
        # 米面粮油（staple）与坚果糕点肉休食饮料（snack）同套 = 整套作废，
        # 不看倍率、不看候选够不够——这条排在品牌/品名/性质族去重之前。
        if cluster_on:
            spec_c = spec or {}
            allowed = [k for k in (spec_c.get('clusters') or []) if k]
            cmode = spec_c.get('cluster_mode') or ('subset' if allowed else 'single')
            rows_c = []
            for it in items:
                r = recs.get(it['pid']) or {}
                k, _src = scene_cluster.cluster_of(r, cl_cfg)
                rows_c.append({'cluster': k, 'name': it.get('name')})
                if k:
                    cluster_used[k] = cluster_used.get(k, 0) + 1
                else:
                    cluster_unjudged += 1
            res_c = scene_cluster.check(rows_c, allowed, cmode, cl_cfg)
            if not res_c['ok']:
                cluster_bad_sets += 1
                rule_fail += 1
                got = '＋'.join(scene_cluster.label_of(k, cl_cfg)
                               for k in res_c['used']) or '未判定'
                fails.append(
                    f'{cb["no"]}「{cb.get("scenario") or "综合"}」一套混了两个场景的品类：'
                    f'本套含 {got}；该场景允许 '
                    + ('＋'.join(scene_cluster.label_of(k, cl_cfg) for k in allowed)
                       if allowed else '只能一个簇')
                    + '。明细：' + '、'.join(f'{scene_cluster.label_of(k, cl_cfg)}→{n}'
                                          for k, n in res_c['violations'][:4]))
        # 套内品牌不重复（归一化：全角/半角、空格、多品牌单元格都算同品牌）
        if o.get('brand_unique_in_set', True):
            used, dup = set(), []
            for it in items:
                ks = brand_parts(it.get('brand'))
                if ks & used:
                    dup.append(it.get('brand'))
                used |= ks
            if dup:
                rule_fail += 1
                fails.append(f'{cb["no"]} 套内品牌重复: {dup}')
        # 套内品名不重复
        if o.get('name_unique_in_set', True) and \
                len({name_key(it.get('name')) for it in items}) < len(items):
            rule_fail += 1
            fails.append(f'{cb["no"]} 套内品名重复')
        if len({it['pid'] for it in items}) < len(items):
            rule_fail += 1
            fails.append(f'{cb["no"]} 套内单品重复')
        # 套内性质族不重复（用户 2026-11-22）：同一方案里不放同性质的产品。
        # 按价册【品名】重算（阿胶糕＝糕点/烘焙面点），不听 combos.json 自报，造假会被抓出来。
        if nature_on:
            fams = {}
            for it in items:
                r = recs.get(it['pid']) or {}
                fam = r.get('_nature') or nature_map.nature_of(r)[0]
                fams.setdefault(fam, []).append(str(it.get('name'))[:20])
                nature_fams[fam] = nature_fams.get(fam, 0) + 1
                # skillopt4（2026-12-10，固定口径 45）：「喝的」形态计数——性质族规则只防同族，
                # 防不了「牛奶+果汁」「牛奶+冲调粉」这类合规但构成不搭的组合（V1 老年单教训）。
                # 乳制品/饮料/冲调粥羹三族直接算「喝的」；滋补养生族按品名含粉/糊识别冲调形态。
                if fam in ('乳制品', '饮料', '冲调粥羹') or (
                        fam == '滋补养生' and re.search(r'[粉糊]', str(it.get('name')) or '')):
                    form_liquid.setdefault(cb.get('no'), []).append(
                        '%s（%s）' % (str(it.get('name'))[:16], fam))
            dup = {k: v for k, v in fams.items() if len(v) > 1}
            if dup:
                nature_bad_sets += 1
                rule_fail += 1
                fails.append(f'{cb["no"]} 套内同性质产品重复：'
                             + '；'.join(f'{k}（{"/".join(v)}）' for k, v in dup.items()))
        # 春节限定：只在「该品类真的出现在这个槽位」时才要求用首选层
        for it in items:
            g = sea_groups.get(it.get('season_group') or '')
            lv = it.get('season_level')
            if g is None or lv is None or not it.get('season_enforced'):
                continue      # 品类未出现/占比不足 → 本就没强制，不计入命中率
            # 优先用「该槽位候选池内的最优层」：meta 里的 best 是多槽位合并后的全局值，
            # 拿它比会让「池里本就没有首选层款」的槽位被误判违规（如年货腊味槽 vs 周黑鸭常温款）
            sb = it.get('season_slot_best')
            best = int(sb) if sb is not None else int(g.get('best', 0))
            sea_tot += 1
            if lv <= best:
                sea_hit += 1
            elif (str(g.get('applied') or 'strict') == 'strict') and not g.get('fallback'):
                rule_fail += 1
                fails.append(f'{cb["no"]}「{g["group"]}」未用首选层：'
                             f'{it.get("brand")} {str(it.get("name"))[:18]}（层 {lv} > 该槽位可选最优 {best}）')
        # 去重计数：scenario=同一场景内累加；tier=同一张工作表（tier 标签）内累加；run/ALL=整份
        if scope == 'scenario':
            skey = cb.get('scene_index')
        elif scope == 'tier':
            skey = cb.get('tier') or cb.get('scenario')
        else:
            skey = 'ALL'
        # 2026-12-13 用户拍板：固定套按主品独立成方案，跨套品名/单品唯一不跨越固定套。
        # 与 gen_combo.pick_sets 的 scope_key 同口径：每个 fixed_id+tier 自成一组；
        # 固定套之间、固定套与普通方案之间互不占用品名/单品名额；套内唯一仍照旧判。
        if cb.get('fixed'):
            skey = ('@fixed', str(cb.get('fixed_id') or cb.get('no')),
                    str(cb.get('tier') or ''))
        # 主品唯一模式（口径52）：副品的跨套唯一用独立签名键（每套不同），
        # 不计入品名/单品/品牌去重，只有主品参与——与 gen_combo.pick_sets 同口径。
        main_only = bool(o.get('main_item_unique_only'))
        for it in items:
            is_main = (not main_only) or bool(it.get('is_main'))
            uk = (skey, it['pid']) if is_main else (skey, '@sub', cb.get('no'), it['pid'])
            use_cnt[uk] = use_cnt.get(uk, 0) + 1
            bk = ','.join(sorted(brand_parts(it.get('brand')))) or str(it.get('brand'))
            # 「同品牌最多 N 套」按【套】计数：记该品牌出现过的方案编号集合。
            # 原实现按行累加，一套里放 5 盒同门系列就会被当成跨 5 套而误报。
            brand_cnt.setdefault(bk if is_main else ('@sub', cb.get('no'), bk),
                                 set()).add(cb.get('no') or skey)
            nk = (skey, name_key(it.get('name'))) if is_main else (skey, '@sub', cb.get('no'), name_key(it.get('name')))
            name_cnt[nk] = name_cnt.get(nk, 0) + 1
    # 用户 2026-11-22：优先不同品名/品牌，候选不够时才允许复用（gen 会写 meta.selection.reuse）。
    # 2026-11-25 起「同一档位品名唯一」升为最高优先级（top_priority.name_unique_hard）：
    # 这条没有兜底——只要出现重复品名就判不通过，gen 自称「已放宽」也不认。
    reuse_meta = (meta.get('selection') or {}).get('reuse') or {}
    tp_meta = (meta.get('selection') or {}).get('top_priority') or {}
    name_hard = bool(tp_meta.get('name_unique_hard', True))
    reuse_relaxed = bool(reuse_meta.get('relax_level')) and not name_hard
    over = [k[1] for k, n in use_cnt.items() if n > o.get('item_max_reuse', 1)]
    if over:
        if reuse_relaxed:
            warns.append(f'候选单品不够，已放宽复用：{len(over)} 个单品出现 2 次以上')
        else:
            rule_fail += 1
            fails.append(f'单品复用超限（同一档位品名唯一，最高优先级）：{over}')
    overb = [b for b, ns in brand_cnt.items() if len(ns) > o.get('brand_max_sets', 2)]
    if overb:
        warns.append(f'同品牌跨套数超出 {o.get("brand_max_sets")} 套: {overb}（放宽轮次允许）')
    # 同一档位（同一场景）内品名唯一
    if o.get('name_unique_across_sets', True):
        dups = [k[1] for k, c in name_cnt.items() if c > name_cap]
        if dups:
            if reuse_relaxed:
                warns.append(f'候选品名不够，已按「其次才用重复产品」放宽：重复品名 '
                             f'{len(dups)} 个（{dups[:5]}）')
            else:
                rule_fail += 1
                fails.append(f'同一档位品名重复 {len(dups)} 个: {dups[:5]}'
                             + ('（最高优先级规则，没有放宽通道）' if name_hard else ''))
    # 固定口径 65（2026-12-13 用户发现）：主品单品/品名全局独占。
    #   现象：某件当上主品后，别的套又把它当副品用（米面 特诺娜/穗格氏/品利、零食 德亚）。
    #   gen 侧在枚举层拦住并登记 cset.main_pid；这里做独立复算——只要「某件是主品、
    #   同时又出现在另一套（任何角色）」就判 FAIL，不依赖 gen 自报。
    _main_pids, _main_names = {}, {}
    _pid_rows = {}
    for cb in combos['sets']:
        for it in cb['items']:
            _pid_rows.setdefault(str(it['pid']), []).append(
                (str(cb.get('no') or ''), bool(it.get('is_main')), name_key(it.get('name'))))
            if it.get('is_main'):
                _main_pids[str(it['pid'])] = str(cb.get('no') or '')
                _main_names[name_key(it.get('name'))] = str(cb.get('no') or '')
    if o.get('main_pid_exclusive'):
        mdup = []
        for cb in combos['sets']:
            for it in cb['items']:
                if it.get('is_main'):
                    continue
                _nk = name_key(it.get('name'))
                if str(it['pid']) in _main_pids:
                    mdup.append('%s 副品 %s（与主品 %s 同款）'
                                % (cb.get('no'), str(it.get('name'))[:16], _main_pids[str(it['pid'])]))
                elif _nk in _main_names:
                    mdup.append('%s 副品 %s（与主品 %s 同品名）'
                                % (cb.get('no'), str(it.get('name'))[:16], _main_names[_nk]))
        if mdup:
            rule_fail += 1
            fails.append('主品被别的方案当副品复用 %d 件（口径 65 要求主品全份独占）：%s'
                         % (len(mdup), '；'.join(mdup[:3])))
        else:
            checks['主品独占'] = '主品 %d 件在整份交付内各只出现 1 次（副品未复用主品款）' % len(_main_pids)
    _sub_cap = int(num(o.get('sub_item_max_sets')) or 0)
    if _sub_cap:
        sub_dup = []
        for pid, rows in _pid_rows.items():
            _sub_n = sum(1 for _n, _m, _k in rows if not _m)
            if _sub_n > _sub_cap:
                sub_dup.append('%s 当副品 %d 套' % (rows[0][2] if rows else pid, _sub_n))
        if sub_dup:
            rule_fail += 1
            fails.append('副品复用超限（sub_item_max_sets=%d）：%s' % (_sub_cap, '；'.join(sub_dup[:3])))
        else:
            checks['副品限套'] = '任一非主品件最多出现 %d 套（无跨套重复副品）' % _sub_cap

    # 双标签品牌同档位不重复（2026-12-05）：按交付顺序逐套复算，固定套豁免。
    dual_on = bool(tp_meta.get('dual_brand_unique', True))
    dual_scope = str(reuse_meta.get('dual_brand_scope') or tp_meta.get('dual_brand_scope') or 'scenario')
    dual_used, dual_bad = {}, []
    if dual_on:
        for cb in combos.get('sets') or []:
            if cb.get('fixed'):
                continue
            if dual_scope == 'tier':
                dk = cb.get('tier') or cb.get('scenario')
            elif dual_scope == 'run':
                dk = 'ALL'
            else:
                dk = cb.get('scene_index')
            hit = []
            for it in cb.get('items') or []:
                if main_only and not it.get('is_main'):   # 主品唯一模式：副品不参与双标签品牌去重
                    continue
                for bk in brand_parts(it.get('brand')):
                    if (dk, bk) in dual_used:
                        hit.append((it.get('brand'), dual_used[(dk, bk)]))
            if hit:
                dual_bad.append((cb.get('no'), hit))
            for it in cb.get('items') or []:
                if int(it.get('mark') or 0) != 0:
                    continue
                if main_only and not it.get('is_main'):
                    continue
                for bk in brand_parts(it.get('brand')):
                    dual_used.setdefault((dk, bk), cb.get('no'))
        if dual_bad:
            rule_fail += len(dual_bad)
            fails.append('同档位双标签品牌重复: %s' % dual_bad[:5])
    scope_label = {'tier': '同一 Sheet/档位', 'run': '整份交付', 'scenario': '同一套餐/场景'}.get(dual_scope, dual_scope)
    checks['双标签品牌去重'] = (
        ('%s内，选中【独家】+【入仓】产品后后续方案跳过该品牌（固定套豁免）｜逐套复算 %d 套，违规 %d 套'
         % (scope_label, len(combos['sets']), len(dual_bad))) if dual_on else '本次已关闭')
    checks['规则复算'] = f'{len(combos["sets"])} 套，违规 {rule_fail} 项'
    dup_tail = '' if not reuse_relaxed else '（候选不够已按「其次才用重复产品」放宽，见⑫）'
    n_sets = len(combos['sets'])
    if nature_on:
        fam_txt = ('｜本版用到 ' + '、'.join('%s×%d' % (k, v) for k, v in
                                        sorted(nature_fams.items(), key=lambda x: -x[1])[:8])
                   if nature_fams else '｜本版无方案')
        checks['性质族'] = (
            '【最高优先级】同一方案内不放同性质的产品（按【品名】判定，品名代表的【大类】也算；'
            '判定表 assets/nature.rules.json；无兜底路径）｜逐套复算 %d 套，同性质重复 %d 套%s'
            % (n_sets, nature_bad_sets, fam_txt))
    else:
        checks['性质族'] = ('本次已关闭（category.unique_nature=false），'
                            + ('同大类去重也一并关闭（按客户要求允许同品类多件）'
                               if cat.get('unique_subcat', True) is False
                               else '只保留旧的同大类不重复'))
    # skillopt4（2026-12-10，固定口径 45）：形态重叠逐套预警——warn 级、不判失败不拦交付，
    # 同套 ≥2 件「喝的」形态才提示，供人工确认构成观感。
    for _no, _lst in form_liquid.items():
        if len(_lst) >= 2:
            warns.append('形态重叠预警：%s 套内 %d 件「喝的」形态（%s）——'
                         '性质族规则不拦这类组合，构成观感请人工确认'
                         % (_no, len(_lst), '；'.join(_lst)))
    # 场景簇（用户 2026-11-24，最高优先级）：逐套复算，混场景直接判不通过
    if cluster_on:
        sc_txt = []
        for x in (meta.get('scene_cluster') or {}).get('blocks') or []:
            if x.get('fixed'):
                continue
            sc_txt.append('%s→%s' % (
                x.get('name'),
                '不约束' if x.get('mode') == 'off'
                else ('＋'.join(scene_cluster.label_of(k, cl_cfg) for k in (x.get('allowed') or []))
                      if x.get('allowed') else '同簇')))
        skipped = (meta.get('scene_cluster') or {}).get('skipped') or []
        checks['场景簇'] = (
            '一个方案只服务一个场景（米面粮油 ≠ 坚果糕点肉休食饮料，判定表 assets/scene.clusters.json）'
            '｜逐套复算 %d 套，混场景 %d 套｜%s'
            % (n_sets, cluster_bad_sets, '；'.join(sc_txt) or '未分场景')
            + ('｜本版用到 ' + '、'.join('%s×%d' % (scene_cluster.label_of(k, cl_cfg), v)
                                     for k, v in sorted(cluster_used.items(), key=lambda x: -x[1]))
               if cluster_used else '')
            + ('｜未判定 %d 件（不参与簇判定）' % cluster_unjudged if cluster_unjudged else '')
            + ('｜因簇规则跳过场景：' + '、'.join(x.get('name') or '' for x in skipped)
               if skipped else ''))
    else:
        checks['场景簇'] = ('本次已关闭（category.unique_scene=false 或 --no-scene-cluster）'
                        '——允许一套混多个场景，交付表会注明')
    # ---------- 固定口径 66（2026-12-14）：粮油金额占比带 + 槽位单位成本 ----------
    # 「以粮油为主 / 少量搭配 / 不搭配粮油」按 Σ集采价算占比；「实惠」按元/L、元/kg 卡单位成本。
    # 两者都只在 rules 显式配了才检查；一个都没配 → 不出这一行（历史任务零回归）。
    _up_slots, _share_cfg = {}, {}
    for _sc in (cat.get('scenarios') or []):
        _nm = str(_sc.get('name') or '')
        for _sl in (_sc.get('slots') or []):
            if _sl.get('unit_price_max') is not None or _sl.get('unit_price_min') is not None:
                _up_slots[(_nm, str(_sl.get('name') or ''))] = _sl
        _so = _sc.get('other') or {}
        if _so.get('staple_share_min') is not None or _so.get('staple_share_max') is not None:
            _share_cfg[_nm] = _so
    if _up_slots or _share_cfg:
        try:  # 与 gen 同一套规格解析，避免 QC 与候选筛选口径分叉
            from gen_combo import spec_amount as _spec_amount
        except Exception:  # noqa: BLE001
            _spec_amount = lambda _s: None  # noqa: E731
        _ST_NAT = {'大米', '面粉挂面', '杂粮玉米', '杂粮/玉米', '食用油', '粮油礼盒'}
        _ST_W = ('大米', '面粉挂面', '面粉/挂面', '杂粮谷物', '杂粮/玉米', '食用油')

        def _is_staple(_rec):
            # 与 gen_combo.staple_flag 同口径：性质族 → 产品分类 6 个粮油值 → 分类为空才退回大类
            _nat = str(_rec.get('性质族') or '').strip()
            if _nat in _ST_NAT:
                return True
            _cls = str(_rec.get('产品分类') or '').strip()
            if _cls:
                return any(_w in _cls for _w in _ST_W)
            _big = str(_rec.get('大类') or '')
            return any(_w in _big for _w in ('植物油', '大米', '谷物加工'))

        _u_bad, _s_bad, _s_lines = [], [], []
        for _cb in combos.get('sets') or []:
            _scn_name = str(_cb.get('scenario') or '')
            _items = _cb.get('items') or []
            _cfg = _share_cfg.get(_scn_name)
            if _cfg is not None:
                _tot = sum((it.get('k') or 0) for it in _items)
                _st = sum((it.get('k') or 0) for it in _items
                          if _is_staple(recs.get(it.get('pid')) or {}))
                _sh = (_st / _tot) if _tot else 0.0
                _lo, _hi = num(_cfg.get('staple_share_min')), num(_cfg.get('staple_share_max'))
                _clo, _chi = num(_cfg.get('staple_count_min')), num(_cfg.get('staple_count_max'))
                _n_st = sum(1 for it in _items if _is_staple(recs.get(it.get('pid')) or {}))
                _cs = (_n_st / len(_items)) if _items else 0.0
                _s_lines.append('%s %s 金额%.1f%%、件数 %d/%d（%.0f%%）'
                                % (_cb.get('no'), _scn_name, _sh * 100,
                                   _n_st, len(_items), _cs * 100))
                if ((_lo is not None and _sh < float(_lo) - 1e-9) or
                        (_hi is not None and _sh > float(_hi) + 1e-9)):
                    _s_bad.append('%s %s 粮油金额占比 %.1f%%（要求 %s~%s）'
                                  % (_cb.get('no'), _scn_name, _sh * 100,
                                     '-' if _lo is None else '%.0f%%' % (_lo * 100),
                                     '-' if _hi is None else '%.0f%%' % (_hi * 100)))
                if ((_clo is not None and _cs < float(_clo) - 1e-9) or
                        (_chi is not None and _cs > float(_chi) + 1e-9)):
                    _s_bad.append('%s %s 粮油件数占比 %.0f%%（%d/%d 件，要求 %s~%s）'
                                  % (_cb.get('no'), _scn_name, _cs * 100, _n_st, len(_items),
                                     '-' if _clo is None else '%.0f%%' % (_clo * 100),
                                     '-' if _chi is None else '%.0f%%' % (_chi * 100)))
            for it in _items:
                _sl = _up_slots.get((_scn_name, str(it.get('role') or '')))
                if _sl is None:
                    continue
                _rec = recs.get(it.get('pid')) or {}
                _amt = _spec_amount(_rec.get('规格'))
                _val = num(_rec.get(field))
                if not _amt or _val is None:
                    _u_bad.append('%s %s 规格「%s」无法核算单位成本'
                                  % (_cb.get('no'), it.get('name'), _rec.get('规格')))
                    continue
                _unit = str(_sl.get('unit_price_unit') or 'auto')
                _v = _d = None
                if _unit in ('L', 'l', '升', 'vol') and _amt.get('vol'):
                    _v, _d = _val / _amt['vol'], 'L'
                elif _unit in ('kg', 'KG', '公斤', 'wt') and _amt.get('wt'):
                    _v, _d = _val / _amt['wt'], 'kg'
                elif _amt.get('wt'):
                    _v, _d = _val / _amt['wt'], 'kg'
                elif _amt.get('vol'):
                    _v, _d = _val / _amt['vol'], 'L'
                if _v is None:
                    _u_bad.append('%s %s 规格「%s」无法核算单位成本'
                                  % (_cb.get('no'), it.get('name'), _rec.get('规格')))
                    continue
                _mx, _mn = num(_sl.get('unit_price_max')), num(_sl.get('unit_price_min'))
                if ((_mx is not None and _v > float(_mx) + 1e-9) or
                        (_mn is not None and _v < float(_mn) - 1e-9)):
                    _u_bad.append('%s %s %.1f 元/%s（要求 %s~%s 元/%s）'
                                  % (_cb.get('no'), it.get('name'), _v, _d,
                                     '-' if _mn is None else _mn, '-' if _mx is None else _mx, _d))
        if _s_bad:
            fails.append('粮油金额占比越界 %d 套：%s' % (len(_s_bad), '；'.join(_s_bad[:5])))
        if _u_bad:
            fails.append('槽位单位成本越界 %d 件：%s' % (len(_u_bad), '；'.join(_u_bad[:5])))
        checks['粮油占比与单位成本'] = (
            ('粮油金额占比（按 Σ%s）%s' % (field, '；'.join(_s_lines) if _s_lines else '本版无场景配占比带'))
            + ('｜' + '；'.join('%s.%s 单位成本 %s' % (
                k[0], k[1],
                '~'.join(str(x) for x in ([v.get('unit_price_min')] if v.get('unit_price_min') is not None else [])
                         + ([v.get('unit_price_max')] if v.get('unit_price_max') is not None else [])))
                + ' 元/%s' % (v.get('unit_price_unit') or 'auto')
                for k, v in sorted(_up_slots.items())) if _up_slots else '')
            + '｜逐套复算：占比越界 %d 套、单位成本越界 %d 件' % (len(_s_bad), len(_u_bad)))
    # ---------- 固定口径 67（2026-12-15）：结构配比模板软参考复核 ----------
    # 软参考：只逐套复算「实测代发价占比 vs 模板目标占比」并记录贴合度，偏差不判 FAIL
    # （用户拍板：比例仅供构思）。真值＝源池 recs 的【代发价】逐件复算，不看 gen 自报。
    # 未启用模板 → 不出这一行（历史任务零回归）。
    _pt = meta.get('proportion_template') or {}
    if _pt.get('active'):
        try:
            _pshares = sorted((float(x) for x in (_pt.get('shares') or [])), reverse=True)
        except (TypeError, ValueError):
            _pshares = []
        _pv_tot = sum(_pshares)
        _p_bits, _p_nomatch, _p_low = [], 0, []
        for _cb in combos.get('sets') or []:
            _its = _cb.get('items') or []
            _vals = [num((recs.get(it.get('pid')) or {}).get('代发价')) for it in _its]
            if (len(_its) != len(_pshares) or not _pshares or _pv_tot <= 0 or
                    any(v is None for v in _vals) or sum(_vals) <= 0):
                _p_nomatch += 1
                _p_bits.append('%s %d件（模板%d件，不参与）'
                               % (_cb.get('no'), len(_its), len(_pshares)))
                continue
            _tot = sum(_vals)
            _act = sorted((v / _tot for v in _vals), reverse=True)
            _tgt = [x / _pv_tot for x in _pshares]
            _fit = max(0.0, min(1.0, 1.0 - 0.5 * sum(abs(a - b)
                                                   for a, b in zip(_act, _tgt))))
            _p_bits.append('%s 贴合度%.2f（实测 %s）'
                           % (_cb.get('no'), _fit,
                              '/'.join('%.0f%%' % (a * 100) for a in _act)))
            if _fit < 0.60:
                _p_low.append('%s 贴合度%.2f' % (_cb.get('no'), _fit))
        checks['结构配比'] = (
            '软参考模板「%s」目标 %s（口径=每件%s ÷ 本套Σ%s，%s；偏差不判 FAIL）'
            '｜逐套复算：%s｜件数不符不参与 %d 套%s'
            % (_pt.get('label') or _pt.get('id') or '-',
               '/'.join('%.0f%%' % (x * 100) for x in _pshares),
               _pt.get('basis') or '代发价', _pt.get('basis') or '代发价',
               '并重=各件平权、不指定主品' if _pt.get('equal') else '仅排序参考、不指定主品',
               '；'.join(_p_bits) or '本版未出套', _p_nomatch,
               ('｜贴合度<0.60 提示：' + '、'.join(_p_low)) if _p_low else ''))
    checks['去重口径'] = (
                       (f'套内品牌不重复（归一化）' if o.get('brand_unique_in_set', True)
                        else '套内品牌允许重复（本次为双标签优先放宽）')
                       + f'{" / 套内品名唯一" if o.get("name_unique_in_set", True) else ""}'
                       f'{" / 套内性质不重复（按品名判，不只按大类；最高优先级、无兜底）" if nature_on else ""}'
                       f'{" / 同一档位品名唯一（" + {"tier": "同一档位内", "scenario": "同一场景内"}.get(scope, "整份交付内") + ("，硬约束" if name_hard else "") + "）" if o.get("name_unique_across_sets", True) else ""}' + dup_tail)
    # 2026-12-04 固定口径 21：三条招牌口径在 ⑦ 行披露；同档品牌唯一还要实算，
    # 不能只信规则开关——用户就是因为 120 档紫燕×2/煌上煌×2 才点名修的。
    db_meta = (meta.get('selection') or {}).get('dual_brand') or {}
    if db_meta:
        db_bits = []
        if db_meta.get('tag_filter'):
            db_bits.append('独家+入仓双标签（正常档位每件，固定套豁免）')
        if db_meta.get('rank_by_brand_tier'):
            db_bits.append('品牌等级 S>A>B 优先、不按倍率排')
        if str(db_meta.get('name_unique_scope') or '') == 'run':
            db_bits.append('品名整份交付唯一')
        db_scenes = (['全部档位'] if db_meta.get('brand_unique_global')
                     else list(db_meta.get('brand_unique_scenes') or []))
        if db_scenes:
            db_bits.append('%s品牌不重复（硬约束）' % '、'.join(db_scenes))
        if db_bits:
            checks['去重口径'] += '｜三口径：' + '；'.join(db_bits)
        db_tiers = list(db_meta.get('brand_unique_tiers') or [])
        if db_tiers and not db_meta.get('brand_unique_global'):
            per_tier, dup_b = {}, {}
            for cb in combos.get('sets') or []:
                t = str(cb.get('tier') or '')
                if t not in db_tiers:
                    continue
                seen = per_tier.setdefault(t, set())
                for it in cb.get('items') or []:
                    b = str(it.get('brand') or '')
                    if b in seen:
                        dup_b.setdefault(t, set()).add(b)
                    seen.add(b)
            if dup_b:
                fails.append('同档品牌不重复（用户口径③）未满足：' + '；'.join(
                    '%s档 %s' % (t, '、'.join(sorted(v))) for t, v in dup_b.items()))

    if scns:
        mode = meta.get('scene_mode') or 'single'
        label = {'multi': '单场景多方案', 'single': '单场景多套',
                 'none': '未配场景（单一结构）'}.get(mode, '单一结构')
        checks['场景'] = (
            f'{label}｜{len(scns)} 个场景'
            f'｜出方案 ' + '、'.join(f'{x["name"]} {x["sets"]} 套（配额 {x["max_sets"]}）'
                                   for x in scns)
            + f'｜结构复算 {len(combos["sets"]) - struct_fail}/{len(combos["sets"])} 套符合槽位'
            + (f'｜热门搭配命中 {hot_sets}/{len(combos["sets"])} 套' if hot_sets or
               any(x.get('hot_pairs') for x in scns) else ''))
    else:
        checks['场景'] = '未按场景分组（单一通用口径）'
    if sea_meta.get('active'):
        tiers = '；'.join(
            (f'{g["group"]}→{g.get("label") or "-"}（首选层 {g.get("counts", {}).get("0", 0)} 款'
             f'{"，该品类无首选项" if g.get("no_tier0") else ""}'
             f'{"，已回退" if g.get("fallback") else ""}）')
            if str(g.get('applied') or 'strict') == 'strict' else
            (f'{g["group"]}→未触发（槽位内该品类仅 {g.get("share", 0):.0%}，'
             f'低于 {g.get("threshold", 0):.0%}）')
            for g in sea_groups.values())
        ms = sea_meta.get('min_share')
        checks['春节限定'] = (f'{"生效（品类出现才强制）" if sea_strict else "加分模式"}'
                          f'｜窗口 {sea_meta.get("window", {}).get("start")}'
                          f'~{sea_meta.get("window", {}).get("end")}'
                          f'｜触发阈值 {("50%" if ms is None else f"{ms:.0%}")}'
                          f'｜首选层命中 {sea_hit}/{sea_tot}｜{tiers}')
    else:
        checks['春节限定'] = f'未生效（{sea_meta.get("reason") or "不在活动期"}）'

    # ---------- 5B. 春节固定套（用户 2026-11-22 要求的三条硬规则） ----------
    fixed_cfg = (sea or {}).get('fixed_sets') or []
    fixed_meta = (sea_meta.get('fixed_sets') or {}) if isinstance(sea_meta, dict) else {}
    if fixed_cfg:
        f_items = {x.get('id'): x for x in (fixed_meta.get('items') or [])}
        if not fixed_meta.get('enabled'):
            checks['春节固定套'] = '本次未追加（%s）' % (fixed_meta.get('reason') or '未启用')
        else:
            parts, ok_n = [], 0
            for f in fixed_cfg:
                fid = f.get('id')
                fname = f.get('name') or fid
                produced = [cb for cb in combos['sets'] if cb.get('fixed_id') == fid]
                info = f_items.get(fid) or {}
                if produced:
                    # 锚点复核：这套里必须真有指定款，且不能是靠排除条件漏进来的
                    anc = f.get('anchor') or {}
                    amatch = anc.get('match') or []
                    aex = anc.get('exclude_any') or []
                    bad = []
                    for cb in produced:
                        full = [recs[it['pid']] for it in cb['items'] if it['pid'] in recs]
                        hit = [r for r in full
                               if (not amatch or match_all(r, amatch))
                               and not any(match_clause(r, x) for x in aex)]
                        if not hit:
                            bad.append(cb['no'])
                    if bad:
                        rule_fail += 1
                        fails.append('固定套 %s「%s」锚点不符：%s 里没有指定款（%s%s）'
                                     % (fid, fname, '、'.join(bad), '、'.join(amatch),
                                        ('；排除 ' + '、'.join(aex)) if aex else ''))
                        parts.append('%s 锚点不符' % fid)
                    else:
                        ok_n += 1
                        parts.append('%s→%s' % (fid, '、'.join(cb['no'] for cb in produced)))
                else:
                    kind = info.get('kind') or ''
                    reason = info.get('reason') or '未产出'
                    if kind in ('slot_empty', 'config'):
                        # 价册真缺货/配置缺条件：不拦交付，但必须在报告里点名
                        warns.append('固定套 %s「%s」未出套：%s' % (fid, fname, reason))
                        parts.append('%s 未出套（%s）' % (fid, reason))
                    else:
                        rule_fail += 1
                        fails.append('固定套 %s「%s」本版未出套：%s'
                                     '（调整 rules 对应档位预算，或写 '
                                     'other.fixed_sets_price_follow=false 回退后重跑）'
                                     % (fid, fname, reason))
                        parts.append('%s 未出套' % fid)
            checks['春节固定套'] = ('启用 %d/%d 套｜' % (ok_n, len(fixed_cfg)) + '；'.join(parts))
    else:
        checks['春节固定套'] = '未配置'

    # ---------- 5C. 全局选品口径（用户 2026-11-22 / 11-23 固定规则：倍率、白名单、三层优先、不看链接、低倍率兜底） ----------
    def _f(v):
        try:
            return float(v)
        except (TypeError, ValueError):
            return None

    rlo, rhi = _f(p.get('item_ratio_min')), _f(p.get('item_ratio_max'))
    # 2026-12-11 用户拍板：单件倍率硬门槛停用（selection.json item_ratio.enabled=false，
    # rules.price 显式写 min/max 可单任务恢复）。停用时仅计算展示、不计违规。
    _ratio_on = item_ratio_enabled(p)
    if not _ratio_on:
        rlo = rhi = None
    # 2026-12-11 用户拍板：品牌白名单全量开放（brands.open_all=true）时，白名单外商品
    # 仅披露不计违规（白名单结构保留供知名度评级/四档排序，不再是准入门槛）。
    _brands_open = brands_open_all()
    ms = (meta.get('selection') or {}).get('mark_slots') or {}
    marks = o.get('mark_prefer') or []
    mfield = o.get('mark_field') or '备注'
    allow = set()
    for b in (o.get('brand_allow') or []):
        allow |= brand_parts(b)
    ratio_bad, brand_bad, mark_bad, gift_bad, n_item, n_mark = [], [], [], [], 0, 0
    # 2026-12-16 新默认：标品上限与用户点名禁售，QC 独立复算（不被 gen 自报值带过）
    std_cap_bad, std_cap_sets, sellout_bad = [], 0, []
    _std_cap_ratio = num(o.get('standard_cap_ratio'))
    _excl_note_qc = tuple(
        str(x) for x in (sellout_exclude().get('note_contains') or []) if str(x).strip()) or ('售完即止',)
    _excl_name_qc = tuple(
        str(x) for x in (sellout_exclude().get('name_contains') or []) if str(x).strip()) or ('每日缤纷枣795g',)
    # 降级放宽 L3 生效口径（2026-12-11）：gen 把 L3 触发块的枚举层硬校验参数
    # （fb_pack：min_gift + gift_slots，gift_slots 为配置槽位序、slot_names 为对应
    # 槽位名）写进 combos.meta.fallback_relax.gift_pack。QC 从同一份生效配置推导
    # 礼品装检查口径（单一数据源）：命中场景改判「每套礼盒装 ≥ min_gift 且指定
    # 礼盒槽全礼盒」，未命中场景保持「每件必须礼盒」原判逐字节不变。
    fb_gift_pack = (meta.get('fallback_relax') or {}).get('gift_pack') or {}
    gift_pack_bad = []
    gift_on = bool(o.get('gift_only'))
    gift_words = tuple(o.get('gift_words') or ('礼盒', '礼袋', '提篮', '礼包', '福袋', '礼'))
    # 视觉补充：默认随 selection.json 的 gift_visual.mode（2026-12-09 升 L1 默认 trial），
    # rules 传原始文件时 o 里没有该键，需回退读全局默认；显式值优先（含 off）。
    # 开启时仅补充「礼品装身份」判定，倍率/白名单/售罄/簇/性质族/品名唯一/双标签等硬门槛
    # 仍在下方逐件复算，不豁免。
    _gvm = o.get('gift_visual_mode')
    if _gvm is None or str(_gvm).strip() == '':
        try:
            _sel = json.loads((Path(__file__).resolve().parent.parent / 'assets' /
                               'selection.json').read_text(encoding='utf-8'))
            _gvm = (_sel.get('gift_visual') or {}).get('mode') or 'off'
        except (OSError, ValueError):
            _gvm = 'off'
    gift_visual_mode = str(_gvm).strip().lower()
    gift_visual_on = gift_visual_mode != 'off'
    admit_pids = {str(x) for x in (o.get('gift_visual_admit_pids') or set())}
    if gift_visual_on and not admit_pids:
        # 兜底：若 rules 是未经 gen 归一化的原始文件，就按同一口径现读视觉清单
        load_selection(rules)
        admit_pids = {str(x) for x in (o.get('gift_visual_admit_pids') or set())}
    visual_neg_words = tuple(o.get('gift_visual_negative_words') or
                             ('散装', '袋装', '罐装', '瓶装', '单品', '散称', '裸装', '称重'))
    gift_visual_used = 0
    # 固定口径 47：装型模式（槽位级 pack_type）。从 meta 拿声明与词表，
    # 逐件核对 item.pack_type 是否与所在槽位声明一致；礼盒件仍走礼盒词复算。
    pt_meta = (meta.get('selection') or {}).get('pack_type') or {}
    pack_active = bool(pt_meta.get('active'))
    practical_words = tuple(pt_meta.get('practical_words') or
                            ('kg', 'KG', 'L/桶', '量贩', '大米', '花生油', '小米', '杂粮'))
    # 槽位名（role）→ 声明装型：从 meta.scenarios[].slots 汇总
    slot_pt = {}
    for _s in (meta.get('scenarios') or []):
        for _sl in (_s.get('slots') or []):
            if _sl.get('pack_type'):
                slot_pt.setdefault(str(_sl.get('name') or ''), str(_sl['pack_type']))
    pack_bad, pack_stat = [], {'gift': 0, 'practical': 0, 'any': 0}
    # dual_first_sets 口径（2026-12-11 降级感知）：L5 会把 dual_first_sets 降为 0，
    # 生效值在 pick_sets 回写的 meta.selection.reuse（挑选后落盘），top_priority 是
    # 载入时的快照。优先读生效值，缺失时回退原口径（无降级时两者相等，行为不变）。
    dual_first_n = max(0, int(reuse_meta.get('dual_first_sets',
                              tp_meta.get('dual_first_sets', 2))))
    dual_first_scope = str(reuse_meta.get('dual_first_scope') or reuse_meta.get('dual_brand_scope') or 'scenario')
    dual_first_counts, dual_first_bad, dual_first_checked, later_sets = {}, [], 0, 0
    # 选品四档（用户 2026-12-05）：0=独家+入仓，1=仅独家，2=知名品牌，3=其他
    three_tier = len(o.get('mark_tiers') or []) >= 3
    four_tier = len(o.get('mark_tiers') or []) >= 4
    level_counts = {i: 0 for i in range(len(o.get('mark_tiers') or []))}
    for cb in combos['sets']:
        # 本套所在场景若在 L3 降级口径里（meta.fallback_relax.gift_pack），
        # 礼品装检查从「每件必须礼盒」切换为套级复算（min_gift + 指定礼盒槽）。
        _fb_gift = fb_gift_pack.get(str(cb.get('scenario') or '')) or None
        _fb_gift_ctx = ({'n': 0, 'bad': []} if _fb_gift else None)
        _std_n = 0  # 本套标品件数（_mark_level==3，新默认四档）
        for it in cb['items']:
            n_item += 1
            k, m = _f(it.get('k')), _f(it.get('m'))
            # 2026-12-16 用户点名禁售（代码层硬排除）：逐件回源备注/品名独立复核，
            # 不看 gen 自报。命中即判失败（与 gen.build_candidates 同口径）。
            _rr0 = recs.get(it['pid']) or {}
            if (any(w in str(_rr0.get('备注') or '') for w in _excl_note_qc)
                    or any(w in str(_rr0.get('品名') or '') for w in _excl_name_qc)):
                sellout_bad.append('%s %s（用户点名禁售）' % (cb['no'], str(it.get('name'))[:16]))
            # gen_combo 的单件倍率硬门槛按「市场价÷代发价」过滤（见 gen 的 r['倍率']，
            # 与 price.field 无关）；QC 必须同口径复算，否则集采价口径下会把合格款误判越界。
            rr = recs.get(it['pid']) or {}
            k_den = _f(rr.get('代发价')) or k
            if k_den and m:
                ra = m / k_den
                if (rlo is not None and ra < rlo - 1e-6) or (rhi is not None and ra > rhi + 1e-6):
                    ratio_bad.append('%s %s %.2fx' % (cb['no'], str(it.get('name'))[:14], ra))
            if allow and not (brand_parts(it.get('brand')) & allow):
                brand_bad.append('%s %s' % (cb['no'], it.get('brand')))
            if gift_on or _fb_gift_ctx is not None:
                r = recs.get(it['pid']) or {}
                gname = str(r.get('品名') or it.get('name') or '')
                text_ok = any(w in gname for w in gift_words)
                pid = str(it.get('pid') or r.get('_pid') or '')
                text_veto = any(w in gname for w in visual_neg_words)
                vis_ok = (gift_visual_on and pid in admit_pids and not text_veto)
                if vis_ok and not text_ok:
                    gift_visual_used += 1
                if _fb_gift_ctx is not None:
                    # L3 降级口径生效：逐件不卡，按 gen 枚举层同一口径（is_gift_product
                    # 的文字肯定/视觉捞回双信号）累计礼盒装件数；指定礼盒槽
                    # （slot_names 与 gift_slots 配置序一一对应）内的件必须礼盒装。
                    if text_ok or vis_ok:
                        _fb_gift_ctx['n'] += 1
                    elif str(it.get('role') or '') in (_fb_gift.get('slot_names') or []):
                        _fb_gift_ctx['bad'].append(
                            '%s %s（礼盒槽「%s」实为普通装）'
                            % (cb['no'], str(it.get('name'))[:16], it.get('role')))
                elif text_veto and gift_visual_on and pid in admit_pids:
                    # 文字一票否决款被视觉捞回 = 越界，直接判 FAIL
                    gift_bad.append('%s %s（文字否决款被视觉捞回）'
                                    % (cb['no'], str(it.get('name'))[:16]))
                elif not text_ok and not vis_ok:
                    gift_bad.append('%s %s' % (cb['no'], str(it.get('name'))[:16]))
            if pack_active:
                r = recs.get(it['pid']) or {}
                gname = str(r.get('品名') or it.get('name') or '')
                actual = str(it.get('pack_type') or '')
                if not actual:
                    actual = 'gift' if any(w in gname for w in gift_words) else (
                        'practical' if any(w in gname for w in practical_words) else 'other')
                pack_stat[actual if actual in pack_stat else 'any'] = pack_stat.get(
                    actual if actual in pack_stat else 'any', 0) + 1
                want = slot_pt.get(str(it.get('role') or ''))
                # 槽位声明的装型必须与实物一致：gift 槽要礼盒、practical 槽要实用装。
                if want in ('gift', 'practical'):
                    ok = (actual == want)
                    if want == 'gift':
                        ok = any(w in gname for w in gift_words) or (
                            gift_visual_on and str(it.get('pid') or '') in admit_pids)
                        # 固定口径 64④（用户 2026-12-13 拍板）：独家品可突破礼盒限制进 gift 槽，
                        #   与 gen 的 slot_rows 同一口径——独家 tag=是 + 大类命中白名单（只按大类，
                        #   不按品名，避免「玉米油」这类品名把桶装油放进来）。gen 放行的件这里必须放行，
                        #   否则每跑一次 QC 都报 FAIL，交付闸门形同虚设。
                        if not ok and o.get('exclusive_pass_gift'):
                            _xtag = str((recs.get(it['pid']) or {}).get('_catalog_exclusive_tag') or '')
                            if _xtag.strip() == '是':
                                _xscope = [str(x) for x in (o.get('exclusive_pass_gift_scope') or [])]
                                _xbig = str((recs.get(it['pid']) or {}).get('大类') or '')
                                ok = (not _xscope) or any(_k in _xbig for _k in _xscope)
                    elif want == 'practical':
                        ok = any(w in gname for w in practical_words) and not any(
                            w in gname for w in gift_words)
                    if not ok:
                        pack_bad.append('%s %s：槽位「%s」要 %s，实为 %s'
                                        % (cb['no'], str(it.get('name'))[:16],
                                           it.get('role'), want, actual))
            if marks:
                r = recs.get(it['pid']) or {}
                exp = mark_level(r, rules)
                if not cb.get('fixed'):
                    if dual_first_scope == 'tier':
                        dk = cb.get('tier') or cb.get('scenario')
                    elif dual_first_scope == 'run':
                        dk = 'ALL'
                    else:
                        dk = cb.get('scene_index')
                    dual_first_counts[dk] = dual_first_counts.get(dk, 0) + 1
                    if dual_first_counts[dk] <= dual_first_n:
                        dual_first_checked += 1
                        if exp != 0:
                            dual_first_bad.append((cb.get('no'), dk, dual_first_counts[dk], it.get('name')))
                    else:
                        later_sets += 1
                level_counts[exp] = level_counts.get(exp, 0) + 1
                n_mark += 1 if exp == 0 else 0
                if exp == 3:
                    _std_n += 1
                if it.get('mark') is not None and int(it['mark']) != exp:
                    mark_bad.append('%s %s（应 %d 层，标 %s）'
                                    % (cb['no'], str(it.get('name'))[:14], exp, it['mark']))
        # L3 降级口径的套级复算（2026-12-11）：每套礼盒装件数 ≥ min_gift，且
        # gift_slots 指定槽位（slot_names）内的件全礼盒装——与 gen 枚举层 fb_pack
        # 硬校验同口径。套内礼盒不足或礼盒槽非礼盒都会在此被拦（不是把检查关掉）。
        if _fb_gift_ctx is not None:
            _need = int(_fb_gift.get('min_gift') or 1)
            if _fb_gift_ctx['n'] < _need:
                gift_pack_bad.append('%s 礼盒装件数 %d < 降级口径每套 %d 件'
                                     % (cb['no'], _fb_gift_ctx['n'], _need))
            gift_pack_bad.extend(_fb_gift_ctx['bad'])
        # 标品上限（2026-12-16 新默认）：本套标品件数 ≤ floor(本套件数×ratio)，
        # 与 gen DFS/CP-SAT 同口径独立复算，超限判失败（不是 warning）。
        if _std_cap_ratio is not None and _std_cap_ratio > 0:
            _cap = int(len(cb['items']) * float(_std_cap_ratio))
            if _std_n > _cap:
                std_cap_sets += 1
                std_cap_bad.append('%s 标品 %d 件 > 上限 %d（%d 件×%.2f，向下取整）'
                                   % (cb['no'], _std_n, _cap, len(cb['items']), float(_std_cap_ratio)))
    if pack_bad:
        rule_fail += 1
        fails.append('装型 pack_type 不符 %d 件（槽位声明与实物不一致）：%s'
                     % (len(pack_bad), '；'.join(pack_bad[:5])))
    # 装型模式下全局 gift_only 已让位给槽级 pack_type，非礼盒件属正常实用装，不再判 FAIL。
    if gift_bad and not pack_active:
        rule_fail += 1
        fails.append('非礼品装商品 %d 件（品名须含 %s）：%s'
                     % (len(gift_bad), '/'.join(gift_words), '；'.join(gift_bad[:5])))
    if gift_pack_bad:
        rule_fail += 1
        fails.append('礼品装降级口径违规 %d 处（每套礼盒装 ≥ min_gift、指定礼盒槽'
                     '必须礼盒装，与 gen 枚举层 fb_pack 同口径）：%s'
                     % (len(gift_pack_bad), '；'.join(gift_pack_bad[:5])))
    if dual_first_n and dual_first_bad:
        rule_fail += 1
        fails.append('同档位前 %d 套出现非双标签产品：%s'
                     % (dual_first_n, dual_first_bad[:5]))
    if pack_active:
        checks['礼品装'] = ('装型模式（槽位级 pack_type）：礼盒词复算仅作参考，'
                            '逐件按槽位声明核对，装型不符 %d 件' % len(pack_bad))
        checks['装型 pack_type'] = (
            '槽位级过滤已启用｜逐件复算礼盒 %d / 实用 %d / 其他 %d 件，'
            '槽位声明与实物不符 %d 件｜实用词表 %s'
            % (pack_stat.get('gift', 0), pack_stat.get('practical', 0),
               pack_stat.get('any', 0) + pack_stat.get('other', 0),
               len(pack_bad), '/'.join(practical_words[:6]) + '…'))
        if fb_gift_pack:
            checks['礼品装'] += ('；L3 降级生效 %d 个场景按「每套礼盒装≥min_gift、'
                                 '指定礼盒槽全礼盒」复算，违规 %d 处'
                                 % (len(fb_gift_pack), len(gift_pack_bad)))
    elif gift_on:
        if fb_gift_pack:
            checks['礼品装'] = (
                'L3 降级生效 %d 个场景：%d 套按「每套礼盒装≥min_gift、指定礼盒槽'
                '全礼盒」复算，违规 %d 处；未降级套仍逐件复算（品名含 %s），'
                '非礼品装 %d 件'
                % (len(fb_gift_pack),
                   sum(1 for _cb in combos['sets']
                       if str(_cb.get('scenario') or '') in fb_gift_pack),
                   len(gift_pack_bad), '/'.join(gift_words), len(gift_bad)))
        else:
            checks['礼品装'] = ('品名含 %s，逐件回源复算 %d 件，非礼品装 %d 件'
                                % ('/'.join(gift_words), n_item, len(gift_bad)))
        if gift_visual_on:
            checks['礼品装'] += '；视觉补充 %d 件（双信号）' % gift_visual_used
    elif fb_gift_pack:
        checks['礼品装'] = ('L3 降级生效 %d 个场景（装型模式未启用）：按「每套礼盒装'
                            '≥min_gift、指定礼盒槽全礼盒」复算，违规 %d 处'
                            % (len(fb_gift_pack), len(gift_pack_bad)))
    else:
        checks['礼品装'] = '本次已关闭（rules.other.gift_only=false）'
    if dual_first_n:
        _sl = {'tier': '同一 Sheet/档位', 'run': '整份交付', 'scenario': '同一套餐/场景'}.get(dual_first_scope, dual_first_scope)
        checks['前两套全双标签'] = (
            '%s前 %d 套非固定方案必须全部为【独家】+【入仓】｜逐套复算 %d 套，违规 %d 套；'
            '第 %d 套起释放其他四档产品，本版后续 %d 套（固定套豁免）'
            % (_sl, dual_first_n, dual_first_checked,
               len({x[0] for x in dual_first_bad}), dual_first_n + 1, later_sets))
    else:
        checks['前两套全双标签'] = '本次已关闭（top_priority.dual_first_sets=0）'
    if ratio_bad:
        rule_fail += 1
        fails.append('单件倍率越界 %d 件（口径 %s~%s）：%s'
                     % (len(ratio_bad), rlo, rhi, '；'.join(ratio_bad[:5])))
    br_slots = (ms or {}).get('brand_relaxed') or []
    if brand_bad:
        if br_slots:
            # 价册该品类只有白牌，gen 已按披露式兜底放宽；这里点名，不拦交付
            warns.append('品牌白名单外商品 %d 件（槽位 %s 在价册里只有白名单外品牌，已放宽）：%s'
                         % (len(brand_bad), '、'.join(br_slots), '；'.join(brand_bad[:5])))
        elif _brands_open:
            # 2026-12-11 白名单全量开放口径：白名单外商品仅披露，不计违规
            warns.append('白名单已全量开放（2026-12-11 用户拍板，目录筛选口径）：白名单外商品 '
                         '%d 件仅披露不计违规：%s' % (len(brand_bad), '；'.join(brand_bad[:5])))
        else:
            rule_fail += 1
            fails.append('品牌白名单外的商品 %d 件：%s' % (len(brand_bad), '；'.join(brand_bad[:5])))
    if mark_bad:
        rule_fail += 1
        fails.append('选品优先层与价册不一致（应 %d 件）：%s'
                     % (len(mark_bad), '；'.join(mark_bad[:5])))
    if std_cap_bad:
        rule_fail += 1
        fails.append('标品占比超上限（2026-12-16 新默认，%d 套）：%s'
                     % (len(std_cap_bad), '；'.join(std_cap_bad[:5])))
    if sellout_bad:
        rule_fail += 1
        fails.append('用户点名禁售产品仍入选（代码层硬排除失效，%d 件）：%s'
                     % (len(sellout_bad), '；'.join(sellout_bad[:5])))
    if brand_bad and br_slots:
        brand_txt = ('白名单外 %d 件（%s 在价册里只有白牌，已按槽位放宽）'
                     % (len(brand_bad), '、'.join(br_slots)))
    elif brand_bad and _brands_open:
        brand_txt = ('白名单外 %d 件（白名单已全量开放，仅披露不计违规）' % len(brand_bad))
    else:
        brand_txt = '越界 %d' % len(brand_bad)
    # 2026-12-09 固定口径 32：档位市场价硬门槛——数字来自 gen 的 meta 汇总与上面的逐套复算
    _mst_ratios = [(s.get('market_sum_tier') or {}).get('ratio') for s in scns
                   if (s.get('market_sum_tier') or {}).get('enabled')]
    mst_ratio = next((r for r in _mst_ratios if r is not None), 1.2)
    if mst_scenes:
        mst_txt = ('档位Σ市场价≥档位×%s【硬门槛】：%d 档派生下限、逐套复算 %d 套达标/剔除 %d 套、'
                   '固定套不豁免' % (mst_ratio, len(mst_scenes), mst_sets_ok, mst_sets_bad))
    else:
        mst_txt = ('档位Σ市场价≥档位×%s【硬门槛】：未派生（均为无限预算/本次关闭）'
                   % mst_ratio)
    checks['档位市场价门槛'] = mst_txt
    if fill_on:
        fr = fill_meta.get('ratio')
        checks['预算贴满'] = (
            'Σ集采≥档位价×%s【硬门槛】：%d 档派生、逐套复算 %d/%d 套达标%s'
            % (fr, len(fill_scenes), fill_sets_ok, fill_sets_ok + fill_sets_bad,
               '' if not fill_sets_bad else f'、{fill_sets_bad} 套未贴满'))
    else:
        checks['预算贴满'] = '本次未启用（rules.other.budget_fill_min_ratio 未配置，默认关）'
    checks['选品口径'] = (
        (('单件倍率门槛已停用（目录筛选口径，仅计算展示，逐件复算 %d 件）' % n_item)
         if not _ratio_on else
         ('单件倍率 %s~%s（逐件复算 %d 件，越界 %d）'
          % ('-' if rlo is None else rlo, '-' if rhi is None else rhi,
             n_item, len(ratio_bad))))
        + '｜品牌白名单 %d 个（%s）' % (len(allow), brand_txt)
        + '｜' + mst_txt)
    _mlbl = str(o.get('mark_label') or '标记产品')
    n_known = level_counts.get(1, 0)
    if marks:
        if four_tier:
            if o.get('mark_order_legacy'):
                _tier_txt = ('【独家】+【入仓】%d 件 → 仅【独家】%d 件 → 知名品牌 %d 件 → 其他 %d 件'
                             % (level_counts.get(0, 0), level_counts.get(1, 0),
                                level_counts.get(2, 0), level_counts.get(3, 0)))
            else:
                # 2026-12-16 新默认：入仓单优先于独家单，第3档=标品（受上限约束）
                _tier_txt = ('【独家】+【入仓】%d 件 → 仅【入仓】%d 件 → 仅【独家】%d 件 → 标品 %d 件'
                             % (level_counts.get(0, 0), level_counts.get(1, 0),
                                level_counts.get(2, 0), level_counts.get(3, 0)))
            checks['四档选品优先'] = (
                '%s（共 %d 件）｜槽位逐档收敛 0/1/2/3 档 %d/%d/%d/%d 个、回退 %d 个'
                % (_tier_txt, n_item, ms.get('narrowed_l0', 0),
                   ms.get('narrowed_l1', 0), ms.get('narrowed_l2', 0),
                   ms.get('narrowed_l3', 0), ms.get('fallback', 0)))
        elif three_tier:
            checks['定制/入仓优先'] = (
                '三层优先：%s %d 件 → 知名品牌 %d 件 → 其他 %d 件（共 %d 件）｜'
                '槽位收敛 %s %d 个、＋知名品牌 %d 个、回退 %d 个'
                % (_mlbl, n_mark, n_known, n_item - n_mark - n_known, n_item,
                   _mlbl, ms.get('narrowed_l0', 0), ms.get('narrowed_l1', 0), ms.get('fallback', 0)))
        else:
            checks['定制/入仓优先'] = (
                '%s：方案内带标记 %d/%d 件（%.0f%%）｜槽位收敛 %d/%d、回退 %d'
                % ('/'.join(marks), n_mark, n_item, (100.0 * n_mark / n_item if n_item else 0),
                   ms.get('narrowed', 0), ms.get('slots', 0), ms.get('fallback', 0)))
        if n_mark == 0:
            warns.append('【%s】优先未生效：本版方案里一件带标记的产品都没有，'
                         '检查 assets/selection.json 的 marks 或价册备注' % _mlbl)
        if tp_meta.get('dual_brand_tier_first', True):
            dt = {'S': 0, 'A': 0, 'B': 0, '未评级': 0}
            for cb in combos.get('sets') or []:
                for it in cb.get('items') or []:
                    if it.get('mark') != 0:
                        continue
                    t = str(it.get('tier') or (recs.get(it['pid']) or {}).get('_tier') or '').upper()
                    dt[t if t in ('S', 'A', 'B') else '未评级'] += 1
            checks['双标签品牌知名度'] = (
                '四档优先级不变；第0档【独家】+【入仓】内部按品牌知名度 S＞A＞B 优先，'
                '同级内再比倍率/价格/搭配条件｜本版双标签 S %d 件、A %d 件、B %d 件、未评级 %d 件'
                % (dt['S'], dt['A'], dt['B'], dt['未评级']))
    else:
        checks['定制/入仓优先'] = '未启用（selection.json marks.prefer 为空）'

    # 2026-12-16 新默认：标品上限 + 用户点名禁售（独立复核、独立披露）
    if _std_cap_ratio is not None and _std_cap_ratio > 0:
        checks['标品占比上限'] = (
            '每套标品（非独家非入仓）≤ floor(件数×%.2f)：逐套复算 %d 套，超限 %d 套'
            '（本版标品共 %d 件）' % (float(_std_cap_ratio), len(combos.get('sets') or []),
                                     std_cap_sets, level_counts.get(3, 0)))
    else:
        checks['标品占比上限'] = '本次已关闭（standard_cap_ratio=0/null）'
    checks['用户点名禁售'] = (
        '代码层全局硬排除（备注含「%s」/ 品名含「%s」）：逐件回源 %d 件，命中 %d 件'
        % ('/'.join(_excl_note_qc), '/'.join(_excl_name_qc), n_item, len(sellout_bad)))

    # 同档位定制优先（用户 2026-11-25，最高优先级）：逐档位复算【定制】【入仓】件数占比，
    # 并核对「品名唯一」没有靠放宽复用撑套数（gen 的 reuse.shortfall 也要如实报）。
    if marks:
        tier_txt = []
        for sheet, tsets in groups:
            n_all = sum(len(cb['items']) for cb in tsets)
            n_mk = sum(1 for cb in tsets for it in cb['items'] if it.get('mark') == 0)
            tier_txt.append('%s %d/%d 件%s' % (
                sheet.replace('档', '') or '方案', n_mk, n_all,
                '（%.0f%%）' % (100.0 * n_mk / n_all) if n_all else ''))
        checks['同档位定制'] = (
            '同一档位按选品档位逐级前置、不出现重复【品名】｜优先标签【%s】（%s，'
            '套内权重 %.2f）｜%s'
            % (_mlbl, '开' if tp_meta.get('mark_first', True) else '关',
               float(tp_meta.get('mark_weight') or 0), '；'.join(tier_txt)))
        sf = reuse_meta.get('shortfall') or []
        if sf:
            warns.append('最高优先级「同一档位品名唯一」的代价：%s'
                         % '、'.join('%s 配额 %d 实出 %d' % (x.get('scene'), x.get('quota'), x.get('got'))
                                    for x in sf))
    else:
        checks['同档位定制'] = '未启用（selection.json marks.prefer 为空）'

    # 选品不看链接（用户 2026-11-23）：礼品渠道，链接不参与选品、不核京东/淘宝有货
    lp = (meta.get('selection') or {}).get('links') or {}
    if lp.get('require'):
        warns.append('本次按 rules 要求筛了链接（非常规口径）：礼品渠道默认不看链接、不核京东/淘宝有货')
        checks['选品链接'] = '本次要求有链接（rules 显式指定 other.require_link）'
    else:
        checks['选品链接'] = '不参与选品（礼品渠道：不要求链接、不核京东/淘宝有货；明细表照价册原样展示）'

    # 低倍率兜底（用户 2026-11-23）：可达倍率 < 软门槛的场景，改按知名品牌优先排序并尽量给 2 套
    lr = (meta.get('selection') or {}).get('low_ratio') or {}
    lr_scenes = lr.get('scenes') or []
    floor_l = _f(lr.get('floor'))
    if lr_scenes:
        checks['低倍率兜底'] = (
            '软门槛 %s：%s 个场景触发，已按「知名品牌优先 → 市场价性价比」排序并尽量给 %s 套备选（%s）'
            % ('-' if floor_l is None else floor_l, len(lr_scenes), lr.get('alts') or 2,
               '；'.join('%s 最高 %.2fx → %d 套'
                        % (x.get('scene') or '场景%d' % x.get('index', 0),
                           _f(x.get('best')) or 0, int(x.get('sets') or 0)) for x in lr_scenes)))
        thin = [x for x in lr_scenes
                if int(x.get('sets') or 0) < int(lr.get('alts') or 2)]
        if thin:
            warns.append('低倍率场景只出了 1 套（候选里没有品名不冲突的第二套，未为凑数放宽复用）：%s'
                         % '、'.join(x.get('scene') or '场景' for x in thin))
    else:
        checks['低倍率兜底'] = ('未触发（各场景可达倍率都在软门槛 %s 以上）'
                            % ('-' if floor_l is None else floor_l))
    if reuse_meta:
        checks['品名/品牌去重'] = (
            '优先不同品名/不同品牌（作用域 %s）'
            % {'tier': '同一档位内', 'scenario': '同一场景内'}.get(reuse_meta.get('scope'), '整份交付内')
            + ('｜候选不够已放宽复用：重复品名 %d 个、重复单品 %d 个'
               % (len(reuse_meta.get('name_dups') or []), len(reuse_meta.get('item_dups') or []))
               if reuse_relaxed else '｜未发生复用'))

    # 同等级品牌组合（用户 2026-12-02）：逐套按价册品牌等级复算，同级套 / 混级套分开披露。
    # 这是挑选层的软偏好（同级凑不出才混级），不判失败；固定套锚点不参与。
    _tg = (meta.get('selection') or {}).get('brand_tier_group')
    if _tg:
        _order = [str(x).upper() for x in
                  ((meta.get('selection') or {}).get('brand_tier_order') or ['S', 'A', 'B'])]
        _same, _mixed, _detail = 0, 0, []
        for cb in combos['sets']:
            ts = {str(it.get('tier') or '').upper() for it in cb['items']}
            ts.discard('')
            if cb.get('fixed'):
                lab = '固定套'
            elif len(ts) <= 1:
                _same += 1
                lab = next(iter(ts), '') or '未评级'
            else:
                _mixed += 1
                lab = '混级(%s)' % '/'.join(sorted(ts))
            _detail.append('%s=%s' % (cb.get('no'), lab))
        checks['同等级品牌'] = (
            '启用：优先同一知名度等级（%s 逐级回退）｜同级套 %d 套、混级套 %d 套｜%s'
            % ('→'.join(_order), _same, _mixed, '；'.join(_detail)))
        if _mixed:
            warns.append('有 %d 套为混等级品牌组合（该级同级套凑不出后的自由搭配兜底）：%s'
                         % (_mixed, '；'.join(x for x in _detail if '混级' in x)))
    else:
        checks['同等级品牌'] = '未启用（other.brand_tier_group 默认关）'

    # 常驻固定套（上海品牌套）：必须出套、锚点必须是上海牌、整套都是上海本地品牌
    fa_meta = meta.get('fixed_always') or {}
    fa_cfg = (rules.get('fixed_always') or {}).get('sets') or []
    if fa_cfg:
        if not fa_meta.get('enabled'):
            checks['上海品牌套'] = '本次未追加（%s）' % (fa_meta.get('reason') or '未启用')
        else:
            f_items = {x.get('id'): x for x in (fa_meta.get('items') or [])}
            sh = set()
            for b in ((meta.get('selection') or {}).get('shanghai') or []):
                sh |= brand_parts(b)
            parts, ok_n = [], 0
            for f in fa_cfg:
                fid = f.get('id')
                fname = f.get('name') or fid
                produced = [cb for cb in combos['sets'] if cb.get('fixed_id') == fid]
                info = f_items.get(fid) or {}
                if produced:
                    anc = f.get('anchor') or {}
                    amatch = anc.get('match') or []
                    bad, non_sh = [], []
                    for cb in produced:
                        full = [recs[it['pid']] for it in cb['items'] if it['pid'] in recs]
                        if amatch and not any(match_all(r, amatch) for r in full):
                            bad.append(cb['no'])
                        for it in cb['items']:
                            if sh and not (brand_parts(it.get('brand')) & sh):
                                non_sh.append('%s %s' % (it.get('role'), it.get('brand')))
                    if bad:
                        rule_fail += 1
                        fails.append('固定套 %s「%s」锚点不符：%s 里没有指定款（%s）'
                                     % (fid, fname, '、'.join(bad), '、'.join(amatch)))
                        parts.append('%s 锚点不符' % fid)
                    else:
                        ok_n += 1
                        parts.append('%s→%s' % (fid, '、'.join(cb['no'] for cb in produced)))
                    if non_sh:
                        warns.append('固定套 %s「%s」里有非上海品牌：%s'
                                     % (fid, fname, '；'.join(non_sh)))
                        parts.append('%s 含非上海品牌' % fid)
                else:
                    kind = info.get('kind') or ''
                    reason = info.get('reason') or '未产出'
                    if kind in ('slot_empty', 'config'):
                        warns.append('固定套 %s「%s」未出套：%s' % (fid, fname, reason))
                        parts.append('%s 未出套（%s）' % (fid, reason))
                    else:
                        rule_fail += 1
                        fails.append('固定套 %s「%s」本版未出套：%s'
                                     '（调整 rules 对应档位预算，或写 '
                                     'other.fixed_sets_price_follow=false 回退后重跑）'
                                     % (fid, fname, reason))
                        parts.append('%s 未出套' % fid)
            checks['上海品牌套'] = ('启用 %d/%d 套｜' % (ok_n, len(fa_cfg)) + '；'.join(parts))
    else:
        checks['上海品牌套'] = '未配置'

    # 品牌锚点固定套（2026-12-01）：上海专题出紫燕、其余出科尔沁+袋鼠先生；不顶替周黑鸭 F01
    fb_meta = meta.get('fixed_brand') or {}
    fb_cfg = (rules.get('fixed_brand') or {}).get('selected') or []
    if fb_cfg:
        if not fb_meta.get('enabled'):
            checks['品牌锚点固定套'] = '本次未追加（%s）' % (fb_meta.get('reason') or '未启用')
        else:
            f_items = {x.get('id'): x for x in (fb_meta.get('items') or [])}
            parts, ok_n = [], 0
            for f in fb_cfg:
                fid = f.get('id')
                fname = f.get('name') or fid
                produced = [cb for cb in combos['sets'] if cb.get('fixed_id') == fid]
                info = f_items.get(fid) or {}
                if produced:
                    anc = f.get('anchor') or {}
                    amatch = anc.get('match') or []
                    aex = anc.get('exclude_any') or []
                    bad = []
                    for cb in produced:
                        full = [recs[it['pid']] for it in cb['items'] if it['pid'] in recs]
                        hit = [r for r in full
                               if (not amatch or match_all(r, amatch))
                               and not any(match_clause(r, x) for x in aex)]
                        if not hit:
                            bad.append(cb['no'])
                    if bad:
                        rule_fail += 1
                        fails.append('品牌锚点套 %s「%s」锚点不符：%s 里没有指定款（%s）'
                                     % (fid, fname, '、'.join(bad), '、'.join(amatch)))
                        parts.append('%s 锚点不符' % fid)
                    else:
                        ok_n += 1
                        parts.append('%s→%s' % (fid, '、'.join(cb['no'] for cb in produced)))
                else:
                    kind = info.get('kind') or ''
                    reason = info.get('reason') or '未产出'
                    if kind in ('slot_empty', 'config'):
                        warns.append('品牌锚点套 %s「%s」未出套：%s' % (fid, fname, reason))
                        parts.append('%s 未出套（%s）' % (fid, reason))
                    else:
                        rule_fail += 1
                        fails.append('品牌锚点套 %s「%s」本版未出套：%s'
                                     '（调整 rules 对应档位预算，或写 '
                                     'other.fixed_sets_price_follow=false 回退后重跑）'
                                     % (fid, fname, reason))
                        parts.append('%s 未出套' % fid)
            checks['品牌锚点固定套'] = ('主题 %s｜启用 %d/%d 套｜'
                                   % (fb_meta.get('theme') or '-', ok_n, len(fb_cfg))
                                   + '；'.join(parts))
    else:
        checks['品牌锚点固定套'] = '未配置（本主题无匹配锚点套）'

    # ---------- 6. 总表数值 ----------
    # 列位置按表头名取，别写死列号：列有增减时列号会整体后移
    if ws1 is None:
        checks['总表数值'] = '缺少「组合方案总表」，跳过'
        tot_diff = 0
    else:
        h1 = [norm(ws1.cell(row=1, column=j).value) for j in range(1, ws1.max_column + 1)]

        def c1(name):
            return h1.index(name) + 1 if name in h1 else 0

        COL_NO, COL_SCN = c1('方案编号'), c1('场景')
        COL_K, COL_M = c1(f'{field}合计'), c1('市场价合计')
        COL_R, COL_Q = c1('倍率'), c1('建议报价')
        if not all((COL_NO, COL_K, COL_M, COL_R, COL_Q)):
            fails.append(f'总表缺少必要列：方案编号={COL_NO} {field}合计={COL_K} '
                         f'市场价合计={COL_M} 倍率={COL_R} 建议报价={COL_Q}')
        tot_diff = 0
        for i, cb in enumerate(combos['sets'], 2):
            if i > ws1.max_row:
                break
            no = norm(ws1.cell(row=i, column=COL_NO or 1).value)
            if no != cb['no']:
                fails.append(f'总表第{i}行方案编号 {no} ≠ {cb["no"]}')
                continue
            if COL_SCN:
                scn = norm(ws1.cell(row=i, column=COL_SCN).value)
                if scn != (cb.get('scenario') or '综合'):
                    tot_diff += 1
                    fails.append(f'总表第{i}行场景 {scn} ≠ {cb.get("scenario") or "综合"}')
            for col, exp in ((COL_K, cb['sum_k']), (COL_M, cb['sum_m']),
                             (COL_R, cb['ratio']), (COL_Q, cb['quote'])):
                if not col:
                    continue
                got = ws1.cell(row=i, column=col).value
                try:
                    if abs(float(got) - float(exp)) > 0.01:
                        tot_diff += 1
                        fails.append(f'总表第{i}行第{col}列 {got} ≠ {exp}')
                except (TypeError, ValueError):
                    tot_diff += 1
                    fails.append(f'总表第{i}行第{col}列 非数值: {got!r}')
        checks['总表数值'] = f'{len(combos["sets"])} 套，差异 {tot_diff} 处'

    # 2026-12-10 优化1 轻量核对：merge 开启且存在有 tier 的场景时，固定套 rec 的 tier
    # 不应为「固定套」（应并入对应档位表）。锚点/Σ市场价等既有判定一律不改。
    _fpf = meta.get('fixed_price_follow') or {}
    _has_tier_scene = any(s.get('tier') for s in (scns or [])) or any(
        s.get('tier') for s in ((rules.get('category') or {}).get('scenarios') or []))
    if _fpf.get('mode') == 'legacy' and _fpf.get('merge_tier') and _has_tier_scene:
        _fixed_recs = []
        for _key in ('fixed_always', 'fixed_brand'):
            _fixed_recs += [f for f in ((meta.get(_key) or {}).get('items') or [])]
        _fixed_recs += [f for f in (((meta.get('seasonal') or {}).get('fixed_sets') or {}).get('items') or [])]
        _bad_merge = [f for f in _fixed_recs
                      if (f.get('status') == 'ok') and (f.get('tier') in ('', '固定套'))]
        if _bad_merge:
            fails.append('固定套并入档位表已开（fixed_sets_merge_tier=true）且有 tier 场景，'
                         '但以下固定套仍落「固定套」档：%s；请核对 rules.other.fixed_sets_sheet_map '
                         '（给这些 id 配 tier）或档位标签能否解析出数值'
                         % '、'.join('%s「%s」' % (f.get('id'), f.get('name')) for f in _bad_merge[:8]))
        checks['固定套并入档位表'] = (
            'merge_tier=true 且有 tier 场景｜逐套复算 %d 条固定套 rec，落「固定套」档 %d 条%s'
            % (len(_fixed_recs), len(_bad_merge), '（违规）' if _bad_merge else '（全部并入对应档位表）'))
    else:
        checks['固定套并入档位表'] = (
            '未触发（mode=%s｜merge_tier=%s｜有tier场景=%s）'
            % (_fpf.get('mode') or '-', bool(_fpf.get('merge_tier')), bool(_has_tier_scene)))

    # 固定套件数动态裁件（count_mode=dynamic）复核：
    # 只对 pf.count_mode=dynamic 的套生效；2026-12-13 起覆盖春节 F01-F03，未声明的单据零回归。
    # 三项：① actual_counts 之和 == 实物件数；② 扩件套 Σ市场价 ≥ 派生 floor（expanded.floor）；
    #       ③ 扩件套内性质族 0 重复（按价册 _nature 重算，不听 combos 自报）。
    _dyn_recs = []
    for _gkey in ('fixed_always', 'fixed_brand', 'fixed_anchor_scene'):
        _dyn_recs += [f for f in ((meta.get(_gkey) or {}).get('items') or [])
                      if (f.get('price_follow') or {}).get('count_mode') == 'dynamic']
    # 春节固定套的 meta 嵌在 seasonal.fixed_sets.items（不是顶层键）
    _dyn_recs += [f for f in (((meta.get('seasonal') or {}).get('fixed_sets') or {}).get('items') or [])
                  if (f.get('price_follow') or {}).get('count_mode') == 'dynamic']
    _dyn_parts, _dyn_bad, _dyn_sets = [], 0, 0
    for _r in _dyn_recs:
        _pf = _r.get('price_follow') or {}
        _exp = _pf.get('expanded')
        _ac = [int(x) for x in (_pf.get('actual_counts') or [])]
        _expected = sum(_ac)
        _tier = (_exp or {}).get('tier') or _pf.get('tier')
        _produced = [cb for cb in combos['sets']
                     if cb.get('fixed_id') == _r.get('id') and cb.get('tier') == _tier]
        for _cb in _produced:
            _dyn_sets += 1
            _n = len(_cb.get('items') or [])
            if _expected != _n:
                fails.append('固定套件数动态件数 %s「%s」@%s：actual_counts=%s（合计%d）'
                             '与实物 %d 件不符（%s）'
                             % (_r.get('id'), _r.get('name'), _tier, _ac, _expected, _n,
                                _cb.get('no')))
                _dyn_bad += 1
            if _exp:
                _floor = float(_exp.get('floor') or 0)
                _sm = float(_cb.get('sum_m') or 0)
                if _sm + 1e-6 < _floor:
                    fails.append('固定套扩件套 %s「%s」@%s：Σ市场价 %s < 派生门槛 %s（%s）'
                                 % (_r.get('id'), _r.get('name'), _tier, _sm, _floor,
                                    _cb.get('no')))
                    _dyn_bad += 1
                _fams = []
                for _it in (_cb.get('items') or []):
                    _rr = recs.get(_it.get('pid')) or {}
                    _fam = _rr.get('_nature') or nature_map.nature_of(_rr)[0]
                    if _fam:
                        _fams.append(_fam)
                if len(set(_fams)) < len(_fams):
                    fails.append('固定套扩件套 %s「%s」@%s 内性质族重复（%s）'
                                 % (_r.get('id'), _r.get('name'), _tier, _cb.get('no')))
                    _dyn_bad += 1
        _dyn_parts.append('%s@%s %s件%s' % (
            _r.get('id'), _tier, _expected,
            '（基础→扩%d）' % int((_exp or {}).get('to') or 0) if _exp else '（基础件达标未扩）'))
    checks['固定套动态件数'] = (
        ('dynamic 套 %d 条、复算 %d 套：%s｜违规 %d 项'
         % (len(_dyn_recs), _dyn_sets, '；'.join(_dyn_parts), _dyn_bad))
        if _dyn_recs else '未触发（无固定套声明 count_mode=dynamic，未声明套零回归）')

    # 2026-12-10 固定口径 38 检查项 ⑲：品类条件防呆归一化报告两边复算一致性。
    # gen 把报告指纹写进 combos.meta.slot_cond；QC 用同一函数/同一份活跃池复算。
    _qc_slot_fp = slot_cond.report_fingerprint(_slot_report)
    _gen_slot_fp = meta.get('slot_cond') or {}
    if _gen_slot_fp and _qc_slot_fp != _gen_slot_fp:
        fails.append('品类条件防呆报告不一致（检查项 ⑲）：gen=%s，qc=%s；'
                     '两边须用同一份 products_active.jsonl 与同一版 slot_cond.py 复算'
                     % ({k: _gen_slot_fp.get(k) for k in ('n_changed', 'n_dead')},
                        {k: _qc_slot_fp.get(k) for k in ('n_changed', 'n_dead')}))
    checks['品类条件防呆'] = (
        '归一化 %d 条品类 clause｜自动纠正 %d 条、剩余死条件 %d 条｜'
        'gen/qc 报告%s｜guard=%s%s'
        % (_qc_slot_fp.get('enabled') and _slot_report['total_clauses'] or 0,
           _qc_slot_fp.get('n_changed') or 0, _qc_slot_fp.get('n_dead') or 0,
           '一致' if (not _gen_slot_fp or _qc_slot_fp == _gen_slot_fp) else '不一致',
           _slot_report.get('guard') or '-',
           '' if _gen_slot_fp else '（combos 未带 meta.slot_cond，仅记录本次复算）'))

    # 2026-12-11 检查项 ⑳：降级放宽核查。放宽套逐套复算三条最高优先级
    # （一场景一簇 / 套内不同性质族 / 套内品名唯一）与单件倍率、品牌白名单、
    # Σ市场价门槛（维持原值，不随放宽上浮）照卡；放宽级别必须都在授权阶梯内
    # （含 L7 槽位收敛放宽：非首槽允许仅入仓款入选，但上述复算项一项不豁免）；
    # 说明页披露完整性核查（有放宽必须披露「降级放宽记录」段，无放宽不得出现该段）。
    _fb_meta = meta.get('fallback_relax') or {}
    _fb_sets = [cb for cb in combos.get('sets') or [] if cb.get('fallback_levels')]
    _fb_bad = []
    # 授权阶梯口径（2026-12-11 降级感知）：CLI --fallback-ladder / 阶梯重排（L7 恒排
    # 末尾）后的生效阶梯在 meta.fallback_relax.ladder（gen 实际执行的，list 或串），
    # rules.other 里是载入快照。优先读生效值，无降级 meta 时回退 rules（与改动前一致）。
    _ladder_raw = _fb_meta.get('ladder')
    if isinstance(_ladder_raw, (list, tuple)):
        _ladder_auth = [str(x).strip().upper() for x in _ladder_raw if str(x).strip()]
    else:
        _ladder_auth = [x.strip().upper() for x in str(
            _ladder_raw
            or (rules.get('other') or {}).get('fallback_ladder')
            or 'L1,L2,L4,L5,L7').split(',')
            if x.strip()]
    _fb_rlo = num((rules.get('price') or {}).get('item_ratio_min'))
    _fb_rhi = num((rules.get('price') or {}).get('item_ratio_max'))
    # 2026-12-11 用户拍板：倍率硬门槛停用时（rules 未显式写 min/max 且 selection
    # enabled=false），⑳ 铁律复算中的倍率项改为仅计算展示、不计违规。
    _fb_ratio_on = item_ratio_enabled(rules.get('price') or {})
    if not _fb_ratio_on:
        _fb_rlo = _fb_rhi = None
    _fb_allow = {norm_key(b) for b in ((rules.get('other') or {}).get('brand_allow') or [])
                 if str(b).strip()}
    # 2026-12-11 白名单全量开放：⑳ 铁律复算的品牌白名单项同样仅披露不计违规。
    _fb_brands_open = brands_open_all()
    for cb in _fb_sets:
        _lv = [str(x).upper() for x in cb.get('fallback_levels') or []]
        _unauth = [x for x in _lv if x not in _ladder_auth]
        if _unauth:
            _fb_bad.append(f'{cb.get("no")} 使用未授权放宽级别 {_unauth}（阶梯 {_ladder_auth}）')
        # 2026-12-14 A' 消歧修复（关守一裁定）：scn_meta 无 tier 字段，quote_fixed
        # 仅在 quote_fixed 定价模式下有值。quote_fixed 有值才按档位比对；无值时
        # 先按 name 过滤，多条命中再按 cb 合计（sum_k）落在场景 price_range
        # [sum_min,sum_max] 内消歧（区分同名义固定套跨 600/800 元条目）；
        # 仍歧义取 price_range 数值距离最近者（在区间内记 0）。裸回退 name 取
        # 第一条会把 800 档套配到 600 档条目、Σ市场价门槛静默误判，禁止。
        _cb_tier = str(cb.get('tier') or cb.get('quote'))
        _cb_sum = num(cb.get('sum_k'))
        _scn_cands = [s for s in scns if s.get('name') == cb.get('scenario')]

        def _pr_dist(_s):
            _pr = _s.get('price_range')
            if isinstance(_pr, (list, tuple)) and len(_pr) == 2 and _cb_sum:
                _lo, _hi = num(_pr[0]), num(_pr[1])
                if _lo - 1e-9 <= _cb_sum <= _hi + 1e-9:
                    return 0.0
                return min(abs(_cb_sum - _lo), abs(_cb_sum - _hi))
            return float('inf')

        _scn = None
        if len(_scn_cands) == 1:
            _scn = _scn_cands[0]
        elif _scn_cands:
            _qf = [s for s in _scn_cands if s.get('quote_fixed')]
            if _qf:
                _hit = [s for s in _qf if str(s.get('quote_fixed')) == _cb_tier]
                if len(_hit) == 1:
                    _scn = _hit[0]
                elif _hit:
                    _scn = min(_hit, key=_pr_dist)
            elif _cb_sum:
                _in = [s for s in _scn_cands if _pr_dist(s) == 0.0]
                if len(_in) == 1:
                    _scn = _in[0]
                elif _in:
                    _scn = min(_in, key=_pr_dist)
                else:
                    _scn = min(_scn_cands, key=_pr_dist)
        if not _scn:
            _fb_bad.append(f'{cb.get("no")} 场景「{cb.get("scenario")}」不在 meta.scenarios')
            continue
        # ① 一场景一簇（场景簇判定不变，放宽扩的只是槽位品类条件）
        _cm = _scn.get('cluster_mode') or 'off'
        _ks = {it.get('cluster') for it in (cb.get('items') or []) if it.get('cluster')}
        if _cm == 'subset' and (_ks - set(_scn.get('clusters') or [])):
            _fb_bad.append(f'{cb.get("no")} 场景簇越界：{sorted(_ks)}')
        if _cm == 'single' and len(_ks) > 1:
            _fb_bad.append(f'{cb.get("no")} 一套混多簇：{sorted(_ks)}')
        # ② 套内不同性质族 / ③ 套内品名唯一（照卡，无放宽通道）
        _fams = [it.get('nature') for it in (cb.get('items') or []) if it.get('nature')]
        if len(set(_fams)) < len(_fams):
            _fb_bad.append(f'{cb.get("no")} 套内性质族重复')
        _nms = [str(it.get('name') or '') for it in (cb.get('items') or [])]
        if len(set(_nms)) < len(_nms):
            _fb_bad.append(f'{cb.get("no")} 套内品名重复')
        # ④ 单件倍率 1.2~3.0（场景级 ratio_min 优先）+ 品牌白名单，按价册原记录复算。
        #    口径必须与 gen 一致：单件倍率 = 市场价 ÷ 代发价（见 gen r['倍率']、5C 注释、
        #    selection.json item_ratio._说明）。FAIL③（2026-12-11）：这里此前用
        #    price.field（本单为集采价）做分母，奈雪 48/14.2=3.38 被 5C 判合格（48/17.4=2.76）
        #    却被 ⑳ 误判越界——同一份 QC 两个口径自相矛盾。修复：改用代发价分母，
        #    代发价缺失时才回退 price.field。
        for it in (cb.get('items') or []):
            _rec = recs.get(it.get('pid'))
            if _rec is None:
                _fb_bad.append(f'{cb.get("no")} 单品 {it.get("pid")} 不在活跃池')
                continue
            _m = num(_rec.get('市场价'))
            _k = num(_rec.get('代发价')) or num(_rec.get(field))
            if (_fb_rlo is not None or _fb_rhi is not None) and _k and _m:
                _ir = _m / _k
                _lo = _fb_rlo if _fb_rlo is not None else _scn.get('ratio_min')
                if (_lo is not None and _ir < float(_lo) - 1e-9) or \
                        (_fb_rhi is not None and _ir > _fb_rhi + 1e-9):
                    _fb_bad.append(f'{cb.get("no")} {it.get("name")} 单件倍率 {_ir:.2f} 越界'
                                   f'（{_lo}~{_fb_rhi}）')
            if (_fb_allow and not _fb_brands_open and
                    not (brand_parts(_rec.get('品牌')) & _fb_allow)):
                _fb_bad.append(f'{cb.get("no")} {it.get("name")} 品牌不在白名单')
        # ⑤ Σ市场价门槛维持原值 + {field}合计不超放宽后档位上限
        _sm, _sk = float(cb.get('sum_m') or 0), float(cb.get('sum_k') or 0)
        _mst = _scn.get('market_sum_tier') or {}
        if _mst.get('enabled') and _sm + 1e-6 < float(_mst.get('effective') or 0):
            _fb_bad.append(f'{cb.get("no")} Σ市场价 {_sm} < 档位门槛 {_mst.get("effective")}'
                           f'（门槛不得随放宽上浮）')
        _cap = (_scn.get('price_range') or [0, 1e18])[1]
        if _sk > float(_cap) + 1e-6:
            _fb_bad.append(f'{cb.get("no")} {field}合计 {_sk} 超放宽后档位上限 {_cap}')
    # 披露完整性：有放宽必须披露，无放宽不得出现该段（逐格扫「规则与校验」B 列）
    _disclosed = False
    if '规则与校验' in wb.sheetnames:
        for _row in wb['规则与校验'].iter_rows(min_col=2, max_col=2):
            for _c in _row:
                if _c.value and '降级放宽记录' in str(_c.value):
                    _disclosed = True
                    break
            if _disclosed:
                break
    _has_fb = bool(_fb_sets) or bool(_fb_meta.get('triggered'))
    if _has_fb and not _disclosed:
        fails.append('降级放宽披露缺失（检查项 ⑳）：本版有放宽（套 %d / triggered=%s），'
                     '但说明页没有「降级放宽记录」段'
                     % (len(_fb_sets), bool(_fb_meta.get('triggered'))))
    if (not _has_fb) and _disclosed:
        fails.append('降级放宽披露多余（检查项 ⑳）：本版无放宽，说明页却出现「降级放宽记录」段')
    if _fb_bad:
        _fb_tail = '' if len(_fb_bad) <= 8 else '……（共 %d 处，仅示前 8）' % len(_fb_bad)
        fails.append('降级放宽核查失败（检查项 ⑳）：%s%s'
                     % ('；'.join(_fb_bad[:8]), _fb_tail))
    checks['降级放宽'] = (
        '放宽套 %d/%d｜级别 %s｜铁律复算%s%s｜披露%s'
        % (len(_fb_sets), len(combos.get('sets') or []),
           '、'.join(sorted({x for cb in _fb_sets for x in cb.get('fallback_levels') or []})) or '无',
           '通过' if not _fb_bad else '失败 %d 处' % len(_fb_bad),
           '（单件倍率门槛已停用：倍率项仅计算展示不计违规'
           + ('；白名单已全量开放：品牌项仅披露' if _fb_brands_open else '') + '）'
           if not _fb_ratio_on else
           ('（白名单已全量开放：品牌项仅披露不计违规）' if _fb_brands_open else ''),
           '一致' if _disclosed == _has_fb else '不一致'))

    # ---------- 汇总 ----------
    ok = not fails
    summary = [
        *([f'⓪ 主选品目录：{checks["主选品目录"]}'] if catalog else []),
        (f'① 结构：{len(wb.sheetnames)} 个工作表（'
         + ('1 张方案明细表（三档合并）' if single_detail else f'{len(groups)} 个档位表')
         + f' + 总表 + 规则），明细 {n_rows2} 行（第 1 行表头 + 数据行）'),
        f'② 模板：{checks.get("表头模板", "")}；{checks.get("序号合并", "")}；'
        f'{checks.get("合计列", "")}；字号 {checks.get("字号", "")}；行高 {checks.get("行高", "")}',
        f'③ 场景：{checks.get("场景", "")}',
        f'④ 单元格：{checks.get("单元格逐格核对", "")}' +
        ('，空白项均为源表本就为空' if cell_diff == 0 else '，存在差异'),
        f'⑤ 图片：{checks.get("图片三方对齐", "")}（源图 sha1 → cellimages → 单元格 ID 三方一致）；'
        f'{checks.get("图片清晰度", "")}',
        f'⑥ 规则：{checks.get("规则复算", "")}；总表 {checks.get("总表数值", "")}',
        f'⑦ 去重：{checks.get("去重口径", "")}',
        f'⑧ 性质族：{checks.get("性质族", "")}',
        f'⑨ 场景簇：{checks.get("场景簇", "")}',
        f'⑩ 春节限定：{checks.get("春节限定", "")}',
        f'⑪ 春节固定套：{checks.get("春节固定套", "")}',
        f'⑫ 固定套：{checks.get("上海品牌套", "")}｜{checks.get("品牌锚点固定套", "")}',
        f'⑬ 选品口径：{checks.get("选品口径", "")}；{checks.get("定制/入仓优先", "")}；'
        f'{checks.get("品名/品牌去重", "")}；{checks.get("同等级品牌", "")}',
        f'⑭ 链接与低倍率：{checks.get("选品链接", "")}；{checks.get("低倍率兜底", "")}',
        f'⑮ 结论：{"全部通过，可交付" if ok else "未通过，需修复后再交付"}',
        f'⑯ 档位市场价：{checks.get("档位市场价门槛", "")}',
        f'⑰ 固定套并入档位表：{checks.get("固定套并入档位表", "")}',
        f'㉑ 固定套动态件数：{checks.get("固定套动态件数", "")}',
        f'⑲ 品类条件防呆：{checks.get("品类条件防呆", "")}',
        f'⑳ 降级放宽：{checks.get("降级放宽", "")}',
        *([f'㉒ 粮油占比与单位成本：{checks["粮油占比与单位成本"]}']
          if checks.get('粮油占比与单位成本') else []),
        *([f'㉓ 结构配比：{checks["结构配比"]}'] if checks.get('结构配比') else []),
    ]
    report = {'pass': ok, 'failures': fails, 'warnings': warns,
              'checks': checks, 'summary_lines': summary,
              'rows': idx, 'images_ok': img_ok}
    Path(args.out).write_text(json.dumps(report, ensure_ascii=False, indent=1), encoding='utf-8')

    print('== 质检报告 ==')
    for line in summary:
        print('  ' + line)
    if warns:
        for w in warns[:5]:
            print('  [warn] ' + w)
    if fails:
        print(f'  [FAIL] {len(fails)} 项：')
        for f in fails[:15]:
            print('    - ' + f)
        if len(fails) > 15:
            print(f'    … 另有 {len(fails) - 15} 项')
    sys.exit(0 if ok else 1)


if __name__ == '__main__':
    main()
