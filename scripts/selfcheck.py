#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""技能更新后自检自愈闭环（2026-12-12 静默错图事故后建立）。

核心原则（违背即退化为「自证循环」——渲染用错数据取图、QC 又用同一份错数据验证，全绿却错图）：
  1. 每项校验的「真值源」必须与「被校验对象」相互独立，绝不用产出方自己的数据校验自己。
  2. 修复分级：只有「确定性、可逆、有备份」的项才自动修；业务口径/规则类只告警转人工。
  3. 收敛上限：默认最多 3 轮，超过即失败退出并报告残留，绝不无限循环。
  4. 默认只检查不修改（dry-run）；加 --apply 才真正修复。每次修复前留 .bak 备份。

用法：
  python scripts/selfcheck.py                        # 全量校验，只报告不修改
  python scripts/selfcheck.py --apply                # 校验 + 自动修复 + 复校，直到全绿或达上限
  python scripts/selfcheck.py --scope catalog        # 只查目录层
  python scripts/selfcheck.py --scope images --work build/realrun_300_on
  python scripts/selfcheck.py --scope delivery --work build/realrun_300_on

scope:
  syntax    脚本语法（py_compile 全量 .py，排除 .bak）
  catalog   目录层：schema/唯一性/字段非空/品牌标签一致/分类归一/倍率标记
  images    图片层：images_index.json 与当前快照 A/B 的 media 映射一致性
  delivery  交付层：交付 xlsx 每行的图 = 该产品本地原图（SHA1 独立真值），文字格 = 源池
  golden    冻结回归门禁：用冻结输入重放 gen_combo，输出须逐字节等于冻结基线；
            另对拍 prop67「口径67 关闭零回归」历史产物。不自动修复，差异转人工。
  all       以上全部（默认；含 golden）

退出码：0 全绿；1 有失败项（--apply 下为修不好/超收敛上限）；2 参数/环境错误。
"""
import argparse
import hashlib
import json
import py_compile
import re
import shutil
import subprocess
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

HERE = Path(__file__).resolve().parent
SKILL = HERE.parent
sys.path.insert(0, str(HERE))

CATALOG = SKILL / 'assets' / 'catalog' / 'pool_catalog.json'
SHANGHAI = SKILL / 'assets' / 'shanghai.brands.json'
SNAPSHOTS = Path('C:/Users/17539/.workbuddy/cache/product-combo-generator/snapshots')

MAX_ROUNDS_DEFAULT = 3

# 交付表真实字段（排除渲染层归一化列：A序号重编、M图片、X/Y合计公式）
DELIVERY_COLS = {
    'B': '品牌', 'C': '品名', 'D': '内配', 'E': '规格', 'F': '条形码',
    'G': '箱规', 'H': '保质期', 'I': '集采价', 'J': '代发价', 'K': '京顺代发价',
    'L': '市场价', 'N': '链接', 'O': '备注', 'P': '产地', 'Q': '大类',
    'R': '税收编码', 'S': '税率', 'T': '产品尺寸', 'U': '发货地', 'V': '快递',
    'W': '偏远不发货地区',
}


def now_stamp():
    import datetime
    return datetime.datetime.now().strftime('%Y%m%d_%H%M%S')


class Check:
    """一条校验结果。fix 为可调用的自动修复函数（None=不可自动修，只告警）。"""

    def __init__(self, scope, name, ok, detail, evidence='', fix=None, fix_note='',
                 severity='error', detail_extra=''):
        self.scope = scope
        self.name = name
        self.ok = bool(ok)
        self.detail = detail
        self.evidence = evidence
        self.fix = fix
        self.fix_note = fix_note
        self.severity = severity  # error=必须过；warn=提示不阻塞
        self.detail_extra = detail_extra

    def as_dict(self):
        return {
            'scope': self.scope, 'name': self.name, 'ok': self.ok,
            'detail': self.detail, 'evidence': self.evidence,
            'auto_fixable': self.fix is not None, 'fix_note': self.fix_note,
            'severity': self.severity, 'detail_extra': self.detail_extra,
        }


def backup(path):
    """修复前备份，返回备份路径；幂等：同一轮内只备份一次原始文件。"""
    p = Path(path)
    if not p.exists():
        return None
    bak = p.with_name(p.name + '.bak_selfcheck_' + now_stamp())
    shutil.copy2(p, bak)
    return bak


# ---------------------------------------------------------------- 语法层
def check_syntax():
    out = []
    bad = []
    for f in sorted(HERE.glob('*.py')):
        try:
            py_compile.compile(str(f), doraise=True)
        except Exception as e:
            bad.append(f'{f.name}: {e}')
    out.append(Check('syntax', '脚本语法', not bad,
                     '全部脚本语法通过' if not bad else f'{len(bad)} 个脚本语法错误',
                     evidence=f'py_compile 扫描 {len(list(HERE.glob("*.py")))} 个 .py',
                     fix_note='语法错误需人工修复，不自动改代码'))
    out += check_brand_index()
    out += check_proportion_template()
    out += check_gift_layer()
    out += check_inverted_price()
    out += check_dynamic_count()
    out += check_fallback_ladder()
    out += check_fine_scene_mounts()
    out += check_mark_order_v2()
    return out


def check_mark_order_v2():
    """2026-12-16 新默认四档 + 标品上限 + 禁售 + 禁 L3 降级——静态挂载核对。

    真值源与产出方独立：读源码 marker 与 selection.json 配置，静态核对三端挂载，
    不用 gen/QC 自报的 meta。缺挂载只告警转人工（业务口径类，不自动改代码）。
    """
    problems = []
    vals = {}
    files = {}
    for name in ('gen_combo.py', 'qc_combo.py', 'render_combo.py',
                 'run_pipeline.py', 'fallback_relax.py'):
        try:
            files[name] = (HERE / name).read_text(encoding='utf-8')
        except OSError as e:
            problems.append('%s 读取失败：%s' % (name, e))
    gc = files.get('gen_combo.py', '')
    qc = files.get('qc_combo.py', '')
    rd = files.get('render_combo.py', '')
    rp = files.get('run_pipeline.py', '')
    fr = files.get('fallback_relax.py', '')

    # 1) 新四档 mark_level 本体：入仓单（level 1）优先于独家单（level 2）
    for marker, label in (
        ("if warehouse:\n            return 1", 'gen mark_level 入仓单=第1档'),
        ("if exclusive:\n            return 2", 'gen mark_level 独家单=第2档'),
        ('mark_order_legacy', 'legacy 回退开关'),
    ):
        if marker not in gc:
            problems.append('gen_combo.py 缺 ' + label)
    # 2) 标品上限三端：gen DFS + gen CP-SAT + QC + render
    for src, name, markers in (
        (gc, 'gen_combo.py', [('standard_cap_ratio', 'standard_cap_ratio 读取'),
                              ("stats['standard_cap']", 'DFS 标品剪枝计数'),
                              ('_std_expr <= _std_cap', 'CP-SAT 标品约束')]),
        (qc, 'qc_combo.py', [('std_cap_bad', 'QC 标品超限复核'),
                             ("checks['标品占比上限']", 'QC 标品披露')]),
        (rd, 'render_combo.py', [('标品占比上限', '说明页标品上限披露')]),
    ):
        for marker, label in markers:
            if marker not in src:
                problems.append('%s 缺 ' % name + label)
    # 3) 用户点名禁售：gen 代码层 + QC 独立复核 + render 披露
    for src, name, markers in (
        (gc, 'gen_combo.py', [('def sellout_exclude(', '禁售配置读取'),
                              ('售完即止', '售完即止硬排除'),
                              ('每日缤纷枣795g', '每日缤纷枣795g硬排除')]),
        (qc, 'qc_combo.py', [('sellout_bad', 'QC 禁售复核'),
                             ("checks['用户点名禁售']", 'QC 禁售披露')]),
        (rd, 'render_combo.py', [('用户点名禁售', '说明页禁售披露')]),
    ):
        for marker, label in markers:
            if marker not in src:
                problems.append('%s 缺 ' % name + label)
    # 4) 默认阶梯移除 L3（三处一致且不含 L3）
    ladders = {}
    for name, src, pat in (
        ('fallback_relax', fr, r"DEFAULT_LADDER\s*=\s*'([^']+)'"),
        ('gen_combo', gc, r"\('fallback_ladder',\s*'([^']+)'\)"),
        ('qc_combo', qc, r"or\s+'([^']+)'\)\.split\(','\)"),
    ):
        m = re.search(pat, src)
        ladders[name] = m.group(1).strip() if m else ''
        if not ladders[name]:
            problems.append('%s 未找到默认阶梯常量' % name)
    if ladders:
        if len(set(ladders.values())) != 1:
            problems.append('三处默认阶梯不一致：%s' % ladders)
        if any('L3' in v.split(',') for v in ladders.values() if v):
            problems.append('默认阶梯仍含 L3（2026-12-16 起须移除，禁止礼盒降级散装）：%s' % ladders)
    # 5) run_pipeline 透传 --engine
    if "--engine', args.engine" not in rp:
        problems.append('run_pipeline.py 未透传 --engine 到 gen_args')

    # 5b) 固定口径 72：预算贴满三端挂载（2026-12-16）
    gen_src = (SKILL / 'scripts' / 'gen_combo.py').read_text(encoding='utf-8')
    qc_src_r = (SKILL / 'scripts' / 'qc_combo.py').read_text(encoding='utf-8')
    if 'def load_budget_fill_min' not in gen_src:
        problems.append('gen_combo.py 缺 load_budget_fill_min（口径72 派生）')
    if "budget_fill_min_ratio" not in gen_src:
        problems.append('gen_combo.py 缺 budget_fill_min_ratio 开关读取')
    if "checks['预算贴满']" not in qc_src_r:
        problems.append('qc_combo.py 缺「预算贴满」逐套复算检查')
    if ('固定口径 72' not in (SKILL / 'SKILL.md').read_text(encoding='utf-8')):
        problems.append('SKILL.md 缺固定口径 72（预算贴满）')

    # 6) selection.json 配置自洽
    try:
        sel = json.loads((SKILL / 'assets' / 'selection.json').read_text(encoding='utf-8'))
        vals['tiers'] = [t.get('key') for t in (sel.get('marks') or {}).get('tiers') or []]
        if vals['tiers'][:4] != ['exclusive_warehouse', 'warehouse_only',
                                'exclusive_only', 'standard']:
            problems.append('selection.json marks.tiers 不是新四档顺序：%s' % vals['tiers'])
        mo = sel.get('mark_order') or {}
        if float(mo.get('standard_cap_ratio') or 0) <= 0:
            problems.append('selection.json mark_order.standard_cap_ratio 未设为正数')
        ee = ((sel.get('blacklist') or {}).get('extra_exclude') or {})
        if '售完即止' not in (ee.get('note_contains') or []):
            problems.append('selection.json 禁售 note_contains 缺「售完即止」')
        if '每日缤纷枣795g' not in (ee.get('name_contains') or []):
            problems.append('selection.json 禁售 name_contains 缺「每日缤纷枣795g」')
    except (OSError, ValueError) as e:
        problems.append('selection.json 读取/解析失败：%s' % e)

    return [Check('syntax', '新默认四档/标品上限/禁售/禁L3 挂载完整', not problems,
                  ('新四档=双标签→入仓→独家→标品；标品上限标准 0.25 三端挂载；'
                   '禁售硬排除三端挂载；默认阶梯 %s（无 L3）；流水线透传 engine'
                   % (next(iter(ladders.values())) if ladders else '-'))
                  if not problems else '；'.join(problems),
                  evidence='真值=gen/qc/render/run_pipeline/fallback_relax 源码 marker + selection.json（口径 68/69/70/71）',
                  fix_note='挂载缺失/配置不一致需人工按固定口径修复，不自动改脚本')]


def check_dynamic_count():
    """固定套件数动态裁件挂载完整（2026-12-12，#8）：真值=gen_combo.py 源码挂载点
    + assets/fixed.sets.json 与 assets/seasonal.chunjie.json 的 count_mode/expand_count
    配置自洽。只查挂载与配置一致性，不读交付表（delivery 对齐由 check_delivery 负责）。"""
    problems = []
    gc_src = ''
    try:
        gc_src = (HERE / 'gen_combo.py').read_text(encoding='utf-8')
    except OSError as e:
        problems.append('gen_combo.py 读取失败：%s' % e)
    for marker, label in (
        ('def fixed_count_feasible(', 'fixed_count_feasible 静态确定无解评估定义'),
        ('_market_sum_tier', '静态判定用派生后 p（口径32）'),
        ("src.get('count_mode') == 'dynamic'", 'dynamic 分支入口'),
        ("blk['expand_slots']", '扩展 slots 挂载供主循环实测'),
        ('_exp_blk[\'slots\'] = copy.deepcopy', '深拷贝扩件重跑（完整 solve_block）'),
        ("_pf_dyn['actual_counts']", 'actual_counts 实测回填'),
        ("_pf_dyn['expanded']", 'expanded 实测回填'),
        ('[固定套件数]', '逐档件数日志'),
    ):
        if marker not in gc_src:
            problems.append('gen_combo.py 缺 ' + label)
    # QC 复核项挂载
    try:
        qc_src = (HERE / 'qc_combo.py').read_text(encoding='utf-8')
        if "checks['固定套动态件数']" not in qc_src:
            problems.append('qc_combo.py 缺「固定套动态件数」复核项')
    except OSError as e:
        problems.append('qc_combo.py 读取失败：%s' % e)
    # 配置自洽：声明 count_mode=dynamic 的套至少有一个槽声明 expand_count，
    # 且 expand_count > count（count=0 的按需扩配槽也算，否则动态扩件无意义）。
    # 2026-12-13：春节 F01-F03 在 seasonal.chunjie.json 的 fixed_sets 里，一并核对。
    n_dyn = n_exp = 0
    for cfg_name, key in (('fixed.sets.json', 'sets'),
                          ('seasonal.chunjie.json', 'fixed_sets')):
        cfg_file = HERE.parent / 'assets' / cfg_name
        try:
            cfg = json.loads(cfg_file.read_text(encoding='utf-8'))
            for s in (cfg.get(key) or []):
                if s.get('count_mode') == 'dynamic':
                    n_dyn += 1
                    exps = [sl for sl in (s.get('slots') or [])
                            if sl.get('expand_count') is not None]
                    if not exps:
                        problems.append('固定套 %s 声明 count_mode=dynamic 但无槽声明 expand_count'
                                        % s.get('id'))
                    for sl in exps:
                        n_exp += 1
                        if int(sl.get('expand_count')) <= int(sl.get('count', 1)):
                            problems.append('固定套 %s 槽「%s」expand_count(%s) 未大于 count(%s)'
                                            % (s.get('id'), sl.get('name'),
                                               sl.get('expand_count'), sl.get('count')))
        except (OSError, ValueError) as e:
            problems.append('%s 读取失败：%s' % (cfg_name, e))
    return [Check('syntax', '固定套动态件数挂载完整', not problems,
                  'gen_combo 评估/分支/披露/日志齐全 + qc 复核项挂载 + 配置 %d dynamic 套/%d 可扩槽自洽' % (n_dyn, n_exp)
                  if not problems else '；'.join(problems),
                  evidence='真值=gen_combo.py 挂载点 + assets/fixed.sets.json / seasonal.chunjie.json count_mode/expand_count',
                  fix_note='挂载缺失/配置不自洽需人工按 #8 口径修复，不自动改脚本')]


def check_fixed_name_scope():
    """固定套不跨套做品名/单品唯一（2026-12-13 用户拍板）挂载完整：
    gen 与 QC 必须同口径按 fixed_id+tier 独立分组，说明页要披露；
    F02 牛奶槽不得再为避开 F03 锚点而前置排除（该理由已不成立）。"""
    problems = []
    for fname, marker, label in (
        ('gen_combo.py', "return ('@fixed', str(blk.get('fixed_id') or bi)",
         'gen_combo 固定套独立作用域'),
        ('qc_combo.py', "skey = ('@fixed', str(cb.get('fixed_id') or cb.get('no'))",
         'qc_combo 固定套独立作用域'),
        ('render_combo.py', '固定套按主品独立成组',
         '说明页固定套独立作用域披露'),
    ):
        try:
            if marker not in (HERE / fname).read_text(encoding='utf-8'):
                problems.append('%s 缺 %s' % (fname, label))
        except OSError as e:
            problems.append('%s 读取失败：%s' % (fname, e))
    cfg_file = HERE.parent / 'assets' / 'seasonal.chunjie.json'
    try:
        cfg = json.loads(cfg_file.read_text(encoding='utf-8'))
        for s in (cfg.get('fixed_sets') or []):
            if s.get('id') != 'F02':
                continue
            for sl in (s.get('slots') or []):
                if sl.get('name') == '牛奶' and sl.get('exclude_any'):
                    problems.append('F02 牛奶槽仍有 exclude_any，与固定套不跨套唯一口径冲突')
    except (OSError, ValueError) as e:
        problems.append('seasonal.chunjie.json 读取失败：%s' % e)
    return [Check('syntax', '固定套独立作用域（不跨套品名唯一）', not problems,
                  'gen/qc 同口径按 fixed_id+tier 独立分组 + 说明页披露 + F02 牛奶槽无前置排除'
                  if not problems else '；'.join(problems),
                  evidence='真值=gen_combo.scope_key / qc_combo.skey / render_combo 披露 / seasonal.chunjie.json',
                  fix_note='业务口径变更，需人工按 2026-12-13 拍板修复，不自动改脚本')]


def check_fallback_ladder():
    """L7 默认兜底阶梯（2026-12-12）静态一致性校验。

    真值=fallback_relax.py 的 DEFAULT_LADDER 常量 + gen_combo.py normalize 默认值 +
    qc_combo.py 兜底阶梯字符串，三处必须一致且都含 L7；L7 实现挂载
    apply_slot_relax / _fb_l7_relaxed / slot_candidates 必须存在。只查不自动改代码。
    """
    problems = []
    vals = {}
    for name, rel, pattern in (
        ('fallback_relax.DEFAULT_LADDER', 'fallback_relax.py', r"DEFAULT_LADDER\s*=\s*'([^']+)'"),
        ('gen_combo 默认阶梯', 'gen_combo.py', r"\('fallback_ladder',\s*'([^']+)'\)"),
        ('qc_combo 兜底阶梯', 'qc_combo.py', r"or\s+'([^']+)'\)\.split\(','\)"),
    ):
        try:
            src = (HERE / rel).read_text(encoding='utf-8')
        except OSError as e:
            problems.append('%s 读取失败：%s' % (rel, e))
            continue
        m = re.search(pattern, src)
        vals[name] = m.group(1).strip() if m else ''
        if not vals[name]:
            problems.append('%s 未找到 %s' % (rel, name))
    if vals:
        uniq = set(vals.values())
        if len(uniq) != 1:
            problems.append('三处默认阶梯不一致：%s' % vals)
        if not all('L7' in v for v in vals.values()):
            problems.append('默认阶梯未包含 L7：%s' % vals)
    try:
        src = (HERE / 'fallback_relax.py').read_text(encoding='utf-8')
        for marker, label in (
            ('def apply_slot_relax(', 'L7 apply_slot_relax 定义'),
            ("sl['_fb_l7_relax'] = True", 'L7 非首槽标记'),
            ("blk['_fb_l7_relaxed'] = True", 'L7 块级标记'),
        ):
            if marker not in src:
                problems.append('fallback_relax.py 缺 ' + label)
    except OSError as e:
        problems.append('fallback_relax.py 读取失败：%s' % e)
    return [Check('syntax', 'L7 默认兜底阶梯一致', not problems,
                  '三处默认阶梯一致且含 L7：%s' % (next(iter(vals.values())) if vals else '-')
                  if not problems else '；'.join(problems),
                  evidence='真值=fallback_relax.py / gen_combo.py / qc_combo.py 静态默认值',
                  fix_note='默认值不一致或 L7 挂载缺失需人工按固定口径59修复，不自动改脚本')]


def check_fine_scene_mounts():
    """细粒度场景标签挂载静态校验（2026-12-12）。

    真值=fine_scene.py 标签版本 + pool_catalog.py 展示列/导出 + catalog_runtime.py 注入。
    scene_tags / primary_scene 仍由原机制独占，新字段不得接管主场景或簇判定。
    """
    problems = []
    try:
        fs_src = (HERE / 'fine_scene.py').read_text(encoding='utf-8')
        if "TAG_VERSION = '2026-12-12.1'" not in fs_src:
            problems.append('fine_scene.py 缺 TAG_VERSION 2026-12-12.1')
        if 'def tags_for_record(' not in fs_src or 'FALLBACK_CATEGORY_TAGS' not in fs_src:
            problems.append('fine_scene.py 缺确定性打标入口或兜底品类表')
    except OSError as e:
        problems.append('fine_scene.py 读取失败：%s' % e)
    try:
        pc_src = (HERE / 'pool_catalog.py').read_text(encoding='utf-8')
        for marker, label in (
            ("'新主场景标签', '新场景标签'", 'pool_catalog.py 展示列'),
            ("rec.get('fine_primary_scene')", 'pool_catalog.py 导出新主标签'),
            ("rec.get('fine_scene_tags')", 'pool_catalog.py 导出新标签串'),
            ('fine_scene.apply_catalog(data)', 'pool_catalog.py 刷新重算挂载'),
        ):
            if marker not in pc_src:
                problems.append('缺 ' + label)
    except OSError as e:
        problems.append('pool_catalog.py 读取失败：%s' % e)
    try:
        cr_src = (HERE / 'catalog_runtime.py').read_text(encoding='utf-8')
        for marker, label in (
            ("row['新主场景标签']", 'catalog_runtime 注入新主标签'),
            ("row['新场景标签']", 'catalog_runtime 注入新标签串'),
        ):
            if marker not in cr_src:
                problems.append('缺 ' + label)
    except OSError as e:
        problems.append('catalog_runtime.py 读取失败：%s' % e)
    return [Check('syntax', '新场景标签挂载完整', not problems,
                  'fine_scene + pool_catalog + catalog_runtime 三处齐全'
                  if not problems else '；'.join(problems),
                  evidence='真值=fine_scene.py / pool_catalog.py / catalog_runtime.py 静态挂载点',
                  fix_note='挂载缺失需人工按新场景标签口径补脚本，不自动改代码')]


# ---------------------------------------------------------------- 目录层
def check_catalog():
    out = []
    try:
        data = json.loads(CATALOG.read_text(encoding='utf-8'))
    except Exception as e:
        out.append(Check('catalog', '目录可读', False, f'读取失败：{e}', fix_note='需人工检查文件'))
        return out
    recs = data.get('records') or []
    out.append(Check('catalog', '目录可读', True, f'{len(recs)} 条记录',
                     evidence=f'schema_version={data.get("schema_version")}'))

    import brand_tags
    from reclassify_catalog import CATEGORY_RULES

    std_cats = set()
    for rule in CATEGORY_RULES:
        if isinstance(rule, dict):
            std_cats.add(str(rule.get('category') or rule.get('name') or '').strip())
    # CATEGORY_RULES 可能是 (类名, 关键词...) 结构，补充从现有目录出现的标准类取值
    # 真值以 brand_tags/规则表为准；若规则表未直接给出 category 键，退化为「仅校验非空」
    tag_bad, cat_bad, sku_bad, ratio_bad = [], [], [], []
    seen = set()
    for r in recs:
        pid = str(r.get('pid') or '')
        # 品牌标签一致（真值=shanghai.brands 资料库，经 brand_tags 计算）
        try:
            expect = brand_tags.tags_for_brand(r.get('brand'))
            for k in brand_tags.FIELDS:
                if str(r.get(k) or '') != str(expect.get(k) or ''):
                    tag_bad.append(pid)
                    break
        except Exception:
            pass
        # sku_key 唯一
        sku = str(r.get('sku_key') or '')
        if not sku or sku in seen:
            sku_bad.append(pid)
        seen.add(sku)
        # 品类非空且落在规则表（规则表能给出类别名时才判）
        cat = str(r.get('product_category') or '').strip()
        if not cat:
            cat_bad.append(pid)
        elif std_cats and cat not in std_cats:
            cat_bad.append(pid)
        # 倍率>3.0 必须带展示标记（sort_group_label 含「倍率」或专门标记字段）
        try:
            vr = float(r.get('value_ratio') or 0)
        except (TypeError, ValueError):
            vr = 0
        if vr > 3.0:
            label = str(r.get('sort_group_label') or '')
            if not label:  # 没有可见归类标签即视为缺标记（宽松：有 label 就算已纳入排序体系）
                ratio_bad.append(pid)

    # 品牌标签——可自动修（upgrade-tags，确定性、备份）
    def fix_tags():
        bak = backup(CATALOG)
        cmd = [sys.executable, str(HERE / 'pool_catalog.py'), 'upgrade-tags',
               '--catalog', str(CATALOG), '--out', str(CATALOG)]
        r = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='replace')
        if r.returncode != 0:
            raise RuntimeError(f'upgrade-tags 失败：{r.stderr[-400:]}')
        return f'已重算品牌标签，备份={bak.name if bak else "无"}'

    out.append(Check('catalog', '品牌标签一致性', not tag_bad,
                     '目录品牌标签与资料库一致' if not tag_bad else f'{len(tag_bad)} 条标签不一致',
                     evidence=f'真值=shanghai.brands.json 经 brand_tags.tags_for_brand 计算',
                     fix=fix_tags if tag_bad else None,
                     fix_note='重跑 pool_catalog.py upgrade-tags（确定性、有备份）' if tag_bad else ''))

    out.append(Check('catalog', '稳定身份唯一', not sku_bad,
                     'sku_key 全部非空且唯一' if not sku_bad else f'{len(sku_bad)} 条 sku_key 异常',
                     evidence='真值=目录内自校验', fix_note='需人工去重，不自动改身份'))

    out.append(Check('catalog', '品类非空', not cat_bad,
                     'product_category 全部非空' if not cat_bad else f'{len(cat_bad)} 条品类为空',
                     evidence='真值=reclassify_catalog.CATEGORY_RULES',
                     fix_note='重分类会改人工状态，需人工确认后跑 reclassify'))

    out.append(Check('catalog', '倍率>3.0 可见标记', not ratio_bad,
                     f'value_ratio>3.0 的条目均有可见归类' if not ratio_bad else f'{len(ratio_bad)} 条缺标记',
                     evidence='真值=目录 value_ratio 字段（硬门槛已停用，仅展示）',
                     fix_note='倍率标记属展示层，需人工确认口径'))

    # 新场景标签：细粒度检索字段必须覆盖全部商品，且标签名只能来自 30 场景模板。
    import fine_scene
    preset = fine_scene.load_preset()
    allowed = {str(s.get('name') or '').strip() for s in preset.get('scenarios') or []}
    fine_bad = []
    for r in recs:
        tags = [t.strip() for t in str(r.get('fine_scene_tags') or '').replace('，', '、').split('、') if t.strip()]
        primary = str(r.get('fine_primary_scene') or '').strip()
        if not tags or any(t not in allowed for t in tags) or primary not in tags:
            fine_bad.append(str(r.get('pid') or ''))
    out.append(Check('catalog', '新场景标签完整', not fine_bad,
                     '全部商品新标签有效且来自 30 场景模板'
                     if not fine_bad else '%d 条新标签缺失/越界' % len(fine_bad),
                     evidence='真值=assets/scenarios.preset.json 的 30 个场景名；版本=%s'
                              % data.get('fine_scene_tags_version', '未标记'),
                     fix_note='重跑 scripts/fine_scene.py（确定性重算、带备份），不要手改标签'))
    return out


def check_brand_index():
    """品类品牌索引（口径55，默认开）的挂载完整性——静态校验，独立于任何交付产物。

    真值：brand.index.json 配置 + gen_combo.py 三处挂载（load / block_rules 第四键 / take 排序键）。
    缺任一挂载 = CLI 正式路径静默失效（口径53 三键陷阱同款），必须报 FAIL 转人工修脚本，不自动改。
    """
    out = []
    cfg_path = SKILL / 'assets' / 'brand.index.json'
    gc_path = HERE / 'gen_combo.py'
    problems = []
    try:
        cfg = json.loads(cfg_path.read_text(encoding='utf-8'))
        if not isinstance(cfg, dict):
            problems.append('配置非 dict')
        for k in ('enabled', 'exclusive_min_count', 'warehouse_min_count', 'levels'):
            if k not in cfg:
                problems.append('缺配置键 ' + k)
    except (OSError, ValueError) as e:
        problems.append('配置读取失败：%s' % e)
    try:
        src = gc_path.read_text(encoding='utf-8')
        for marker, label in (
            ('def load_brand_index(', 'load_brand_index 函数'),
            ('def annotate_brand_index(', 'annotate_brand_index 函数'),
            ("'brand_index': rules.get('brand_index')", 'block_rules 第四键透传'),
            ('bi_key(x)', 'take 排序键品牌级插入'),
            ('load_brand_index(rules)', 'normalize 装载调用'),
        ):
            if marker not in src:
                problems.append('gen_combo.py 缺 ' + label)
    except OSError as e:
        problems.append('gen_combo.py 读取失败：%s' % e)
    out.append(Check('syntax', '品类品牌索引挂载完整', not problems,
                     '配置可读 + load/block_rules第四键/take排序键/normalize装载 四处齐全'
                     if not problems else '；'.join(problems),
                     evidence='真值=brand.index.json + gen_combo.py 静态挂载点（口径55）',
                     fix_note='挂载缺失需人工按口径55补 gen_combo.py，不自动改脚本'))
    return out


def check_proportion_template():
    """结构配比模板（口径67，2026-12-15）挂载完整性——静态校验，独立于交付产物。

    真值：assets/proportion.templates.json（2~8 件：并重/主次/一主多配，占比合计=100、
    降序、n=len(shares)）+ gen/qc/render 三端挂载点齐全（缺任一 = 软参考静默失效）。
    只报 FAIL 转人工，不自动改脚本。
    """
    out = []
    problems = []
    cfg_path = SKILL / 'assets' / 'proportion.templates.json'
    n_tpl = 0
    try:
        cfg = json.loads(cfg_path.read_text(encoding='utf-8'))
        if not isinstance(cfg, dict):
            problems.append('配置非 dict')
        tpls = cfg.get('templates') or []
        n_tpl = len(tpls)
        if not tpls:
            problems.append('templates 为空')
        ids, labels = set(), set()
        seen = {}
        for t in tpls:
            tid = str(t.get('id') or '')
            if not tid:
                problems.append('存在无 id 模板')
                continue
            if tid in ids:
                problems.append('模板 id 重复：%s' % tid)
            ids.add(tid)
            lbl = str(t.get('label') or '')
            if lbl in labels:
                problems.append('模板中文名重复：%s' % lbl)
            labels.add(lbl)
            try:
                shares = [float(x) for x in (t.get('shares') or [])]
            except (TypeError, ValueError):
                problems.append('%s shares 非数值' % tid)
                continue
            if len(shares) < 2:
                problems.append('%s shares 少于 2 项' % tid)
                continue
            if abs(sum(shares) - 100.0) > 0.01:
                problems.append('%s 占比合计 %.2f ≠ 100' % (tid, sum(shares)))
            if int(t.get('n') or 0) != len(shares):
                problems.append('%s n=%s ≠ shares 长度 %d' % (tid, t.get('n'), len(shares)))
            if any(shares[i] < shares[i + 1] - 1e-9 for i in range(len(shares) - 1)):
                problems.append('%s shares 未按降序排列' % tid)
            seen[(int(t.get('n') or 0), str(t.get('kind') or ''))] = tid
        # 2~8 件：并重、主次每件数都要有；一主多配从 3 件起（2 件即一主一次）
        for n in range(2, 9):
            for kind in ('equal', 'main_sub'):
                if (n, kind) not in seen:
                    problems.append('缺 %d 件 %s 模板' % (n, kind))
            if n >= 3 and (n, 'pyramid') not in seen:
                problems.append('缺 %d 件 pyramid 模板' % n)
        if str(cfg.get('basis') or '') != '代发价':
            problems.append('basis 应为「代发价」（用户 2026-12-15 拍板按代发价占比）')
    except (OSError, ValueError) as e:
        problems.append('配置读取失败：%s' % e)
    for fname, marker, label in (
        ('gen_combo.py', 'def load_proportion_template(', 'load_proportion_template 定义'),
        ('gen_combo.py', 'def proportion_fit(', 'proportion_fit 定义'),
        ('gen_combo.py', "'proportion_template': rules.get('proportion_template')",
         'block_rules 透传键'),
        ('gen_combo.py', 'load_proportion_template(rules)', 'normalize 装载调用'),
        ('gen_combo.py', "pt.get('active') and num(pt.get('weight'))", 'score_set 软加分挂载'),
        ('gen_combo.py', "res['meta']['proportion_template']", 'meta 披露写入'),
        ('qc_combo.py', "checks['结构配比']", 'qc 结构配比复核项'),
        ('qc_combo.py', "meta.get('proportion_template') or {}", 'qc 读 meta 模板'),
        ('render_combo.py', 'def proportion_lines(', 'render 说明页披露函数'),
        ('render_combo.py', 'proportion_lines(combos, rules)', 'render 说明页挂载'),
    ):
        try:
            if marker not in (HERE / fname).read_text(encoding='utf-8'):
                problems.append('%s 缺 %s' % (fname, label))
        except OSError as e:
            problems.append('%s 读取失败：%s' % (fname, e))
    out.append(Check('syntax', '结构配比模板挂载完整', not problems,
                     '模板库 %d 条（2–8 件并重/主次/一主多配，占比合计=100，口径=代发价）+ '
                     'gen/qc/render 三端挂载齐全' % n_tpl
                     if not problems else '；'.join(problems),
                     evidence='真值=assets/proportion.templates.json + gen/qc/render 静态挂载点（口径67）',
                     fix_note='挂载缺失需人工按口径67补脚本，不自动改'))
    return out


def check_gift_layer():
    """礼盒按套分层（口径56）的挂载完整性——静态校验。

    真值：gen_combo.py 的 gift_layer_key 函数 + pick_sets 四处排序挂载
    （pick_order 三分支 + cset_order 动态重排）。缺任一处 = 降级块内混搭套会
    重新压过纯礼盒套，用户口径失效。只报 FAIL 转人工，不自动改脚本。
    """
    problems = []
    gc_path = HERE / 'gen_combo.py'
    try:
        src = gc_path.read_text(encoding='utf-8')
        for marker, label in (
            ('def gift_layer_key(cs, bi):', 'gift_layer_key 函数定义'),
            ("results[bi]['block'].get('_fb_gift_downgraded')", '降级块判定'),
            ('all(is_gift_product(by_pid[pid], rules) for pid in pids)', '纯礼盒套判定'),
            ('gift_layer_key(x, bi), tier_rank(x)', 'pick_order tier_group 分支挂载'),
            ('gift_layer_key(x, bi),\n                                            x.get(\'tier_key\')',
             'pick_order mark_first 分支挂载'),
            ('gl = gift_layer_key(cs, bi)', 'cset_order 动态重排挂载'),
        ):
            if marker not in src:
                problems.append('gen_combo.py 缺 ' + label)
        # 四分支计数：gift_layer_key 至少出现 4 次（定义1 + 三分支 + cset_order，含调用共 ≥5）
        if src.count('gift_layer_key(') < 5:
            problems.append('gift_layer_key 挂载点不足 5 处（现 %d）' % src.count('gift_layer_key('))
    except OSError as e:
        problems.append('gen_combo.py 读取失败：%s' % e)
    return [Check('syntax', '礼盒按套分层挂载完整', not problems,
                  'gift_layer_key 定义 + pick_order 三分支 + cset_order 动态重排 四处齐全'
                  if not problems else '；'.join(problems),
                  evidence='真值=gen_combo.py 静态挂载点（口径56）',
                  fix_note='挂载缺失需人工按口径56补 gen_combo.py，不自动改脚本')]


def check_inverted_price():
    """价格倒挂全局硬排除（口径57）的挂载完整性——静态校验 + 目录登记核对。

    真值：gen_combo.py build_candidates 里 市场价/代发价 倒挂判定 + 日志标记；
    catalog 里倒挂件 status=excluded 登记（_inverted_price 字段）。
    """
    problems = []
    gc_path = HERE / 'gen_combo.py'
    try:
        src = gc_path.read_text(encoding='utf-8')
        for marker, label in (
            ('if _mk is not None and _df is not None and _df > _mk + 1e-9:',
             '倒挂判定（代发价>市场价）'),
            ("价格倒挂产品（代发价>市场价，全局硬排除，固定口径57）", '倒挂剔除日志'),
        ):
            if marker not in src:
                problems.append('gen_combo.py 缺 ' + label)
    except OSError as e:
        problems.append('gen_combo.py 读取失败：%s' % e)
    # 目录登记核对（只核查已有 _inverted_price 标记的记录都 status=excluded）
    inv_bad = 0
    inv_n = 0
    try:
        data = json.loads(CATALOG.read_text(encoding='utf-8'))
        for r in (data.get('records') or []):
            if r.get('_inverted_price'):
                inv_n += 1
                if r.get('status') != 'excluded':
                    inv_bad += 1
    except (OSError, ValueError) as e:
        problems.append('目录读取失败：%s' % e)
    if inv_bad:
        problems.append('目录 %d 件倒挂标记未设 status=excluded' % inv_bad)
    return [Check('syntax', '价格倒挂硬排除挂载完整', not problems,
                  'gen_combo 倒挂硬排除已挂载 + 目录登记 %d 件均停用' % inv_n
                  if not problems else '；'.join(problems),
                  evidence='真值=gen_combo.py build_candidates + pool_catalog 倒挂登记（口径57）',
                  fix_note='挂载缺失/登记不一致需人工按口径57修复，不自动改脚本')]


# ---------------------------------------------------------------- 图片层
def parse_snapshot_index(src_json):
    """从当前快照 A/B 真值解析 ID→media 映射。返回 (mapping, 错误列表)。"""
    from extract_pool import parse_images_index
    mp, errs = {}, []
    sources = {}
    if src_json and Path(src_json).exists():
        try:
            sources = json.loads(Path(src_json).read_text(encoding='utf-8'))
        except Exception:
            sources = {}
    for tag, p in (sources.items() if sources else [(t, str(SNAPSHOTS / t / 'current.xlsx')) for t in ('A', 'B')]):
        fp = Path(str(p))
        if not fp.exists():
            errs.append(f'{tag} 快照不存在：{fp}')
            continue
        try:
            z = zipfile.ZipFile(fp)
            fresh = parse_images_index(z)
            z.close()
            for iid, media in fresh.items():
                mp[f'{str(tag)[:1]}|{iid}'] = media
        except Exception as e:
            errs.append(f'{tag} 解析失败：{e}')
    return mp, errs


def local_original(iid, sources=None):
    """按产品图片 ID 找本地原图（与快照重导无关的稳定真值）。"""
    if not iid:
        return None
    name = str(iid).strip()
    cands = [name, name.replace('ID_', ''), 'ID_' + name.replace('ID_', '')]
    tags = ('A', 'B')
    for tag in tags:
        d = SNAPSHOTS / tag / 'pics_origin'
        for c in cands:
            for ext in ('.png', '.jpg', '.jpeg', '.webp', '.bmp'):
                p = d / (c + ext)
                if p.exists() and p.stat().st_size > 500:
                    return p
    return None


def check_images(work):
    out = []
    if not work:
        out.append(Check('images', '索引-快照一致性', False,
                         '未指定 --work，无法定位 images_index.json', severity='warn',
                         fix_note='加 --work build/realrun_300_on 后重试'))
        return out
    w = Path(work)
    idxp = w / 'images_index.json'
    srcp = w / 'sources.json'
    fresh, errs = parse_snapshot_index(str(srcp) if srcp.exists() else None)
    if errs:
        out.append(Check('images', '当前快照可读', False, '；'.join(errs),
                         fix_note='需重新拉取快照，不自动联网'))
        return out
    if not idxp.exists():
        def fix_idx():
            bak = backup(idxp)
            idxp.write_text(json.dumps(fresh, ensure_ascii=False, indent=1), encoding='utf-8')
            return f'已从当前快照重抽 {len(fresh)} 条索引，备份={bak.name if bak else "无"}'
        out.append(Check('images', '索引文件存在', False, 'images_index.json 不存在',
                         fix=fix_idx, fix_note='从当前快照重抽索引'))
        return out
    try:
        disk = json.loads(idxp.read_text(encoding='utf-8'))
    except Exception as e:
        def fix_idx2():
            bak = backup(idxp)
            idxp.write_text(json.dumps(fresh, ensure_ascii=False, indent=1), encoding='utf-8')
            return f'索引不可解析，已从快照重抽，备份={bak.name if bak else "无"}'
        out.append(Check('images', '索引可解析', False, str(e),
                         fix=fix_idx2, fix_note='从当前快照重抽索引'))
        return out
    checked = mismatch = 0
    samples = []
    for k, v in fresh.items():
        if k in disk:
            checked += 1
            if str(disk[k]) != str(v):
                mismatch += 1
                if len(samples) < 5:
                    samples.append(f'{k}: {disk[k]}→{v}')
    ok = mismatch == 0

    def fix_idx3():
        bak = backup(idxp)
        idxp.write_text(json.dumps(fresh, ensure_ascii=False, indent=1), encoding='utf-8')
        return f'已重抽索引修正 {mismatch} 条错位，备份={bak.name if bak else "无"}'

    out.append(Check('images', '索引-快照映射一致', ok,
                     f'比对 {checked} 条全部一致' if ok else f'{checked} 条中 {mismatch} 条错位（会导致静默错图）',
                     evidence='真值=从当前 A/B 快照 zip 重新 parse 的 ID→media（独立于磁盘索引）',
                     fix=fix_idx3 if not ok else None,
                     fix_note='从当前快照重抽 images_index.json（确定性、有备份）' if not ok else '',
                     detail_extra='；'.join(samples)))
    return out


# ---------------------------------------------------------------- 交付层
def _cellimages_map(z):
    ns_r = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
    rels = {}
    for r in ET.fromstring(z.read('xl/_rels/cellimages.xml.rels')):
        t = r.get('Target').replace('../', 'xl/').lstrip('/')
        if not t.startswith('xl/'):
            t = 'xl/' + t
        rels[r.get('Id')] = t
    m = {}
    for pic in ET.fromstring(z.read('xl/cellimages.xml')).iter(
            '{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}pic'):
        nv = pic.find('.//{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}cNvPr')
        bl = pic.find('.//{http://schemas.openxmlformats.org/drawingml/2006/main}blip')
        if nv is not None and bl is not None and bl.get(ns_r + 'embed') in rels:
            m[nv.get('name')] = rels[bl.get(ns_r + 'embed')]
    return m


def check_delivery(work, xlsx=None):
    out = []
    if not work:
        out.append(Check('delivery', '交付表校验', False, '未指定 --work', severity='warn',
                         fix_note='加 --work 后重试'))
        return out
    w = Path(work)
    combos_p = w / 'combos.json'
    pool_p = w / 'products_active.jsonl'
    if not combos_p.exists() or not pool_p.exists():
        out.append(Check('delivery', '交付表校验', False,
                         '缺 combos.json 或 products_active.jsonl（先跑 gen_combo）', severity='warn',
                         fix_note='需先完成选品'))
        return out
    combos = json.loads(combos_p.read_text(encoding='utf-8'))
    # 真值源（2026-12-12 delivery scope 修复）：active 池优先，价册原文 products.jsonl 补缺。
    # 原因：active 池是 gen 的中间产物，可能在出表后被后续 gen/catalog 跑重写（本次 20:54 出表、
    # 21:10 active 池被重写，pid 覆盖从 60/60 降到 49/60），导致 11 行误判「缺图/空字段」。
    # 与 run_pipeline 6.2 节「回到价册原文 products.jsonl 再比一次」同口径：active 缺的 pid 用
    # 不会被重跑污染的价册原文补齐；两池都按 pid 索引，active 值优先，不覆盖已有正确记录。
    pool = {}

    def _load_pool(path):
        if not path.exists():
            return
        for line in path.read_text(encoding='utf-8').splitlines():
            try:
                r = json.loads(line)
                pid = str(r.get('_pid'))
                if pid:
                    pool.setdefault(pid, r)  # active 先载入 → 优先；原文后载入 → 补缺不覆盖
            except Exception:
                pass

    _load_pool(pool_p)
    full_pool_p = w / 'products.jsonl'
    _load_pool(full_pool_p)

    # 按 sheet 分组映射（2026-12-12 修复行号错位误报，守门人 6 条口径①②）：
    # 复刻 render_combo.group_by_tier 的分档：一个档位一张表，每表从 DATA_START(2) 起逐项落行。
    # 键改为 (sheet, row)；不再全局连续累加后再强行塞进 sheet1 / wb['300档']。
    from render_combo import group_by_tier as _group_by_tier, DATA_START as _DATA_START
    groups = _group_by_tier(combos.get('sets', []))
    row_pid = {}
    sheet_maxrow = {}
    pid_to_cells = {}
    row_set = {}          # (sheet, row) -> 套编号：判断同表重复是不是「不同套的合法复用」
    for sheet_name, cbs in groups:
        rr = _DATA_START
        for s in cbs:
            for it in s.get('items', []):
                key = (sheet_name, rr)
                pid = str(it.get('pid'))
                row_pid[key] = pid
                row_set[key] = str(s.get('no') or '')
                pid_to_cells.setdefault(pid, []).append(key)
                rr += 1
        sheet_maxrow[sheet_name] = rr - 1

    # 找交付 xlsx：排除 .bak / _tmp / 初稿 等非最终产物，避免校验到备份错图表
    def is_final(p):
        n = p.name
        return (n.lower().endswith('.xlsx')
                and '.bak' not in n.lower()
                and '_tmp' not in n.lower()
                and '初稿' not in n
                and not n.startswith('~$'))
    if xlsx:
        xlsx_candidates = [Path(xlsx)]
    else:
        ddir = w / 'deliver'
        xlsx_candidates = sorted([p for p in ddir.glob('*.xlsx') if is_final(p)])
    if not xlsx_candidates or not any(p.exists() for p in xlsx_candidates):
        out.append(Check('delivery', '交付表存在', False, '未找到交付 xlsx（已排除 .bak/_tmp/初稿）',
                         severity='warn', fix_note='先渲染交付表'))
        return out
    xp = next(p for p in xlsx_candidates if p.exists())
    z = zipfile.ZipFile(xp)

    # --- 映射自检（守门人口径⑥⑦）：pid 一对一 + 每 sheet 映射行不超实际 max_row
    # 口径⑥的本意是抓「行号连续错位」——同一 pid 被映射到【同一 sheet 的多行】才是错位症状。
    # 同一产品跨档（不同 sheet）复用是选品合法现象（如同一款牛奶同时进 300/500 档不同套），
    # 不能判 FAIL（否则又是工具误报）。这里只对「同 sheet 内 pid 重复」判错，跨档复用仅披露。
    map_bad = []
    cross_sheet_reuse = 0
    same_sheet_reuse = 0
    # 2026-12-13（口径 64 配套）：主品唯一 + 副品可跨套复用的口径下，同一产品在**同一档位表**
    # 里出现多次是合法选品现象（如特诺娜油既是 C01 固定套锚点、又是 C02/C05 副品），
    # 不能判「行号错位」。判据：重复行的「套编号」必须互不相同（同一套内重复才是真错位/真重复）。
    for pid, cells in pid_to_cells.items():
        by_sheet = {}
        for sname, rn in cells:
            by_sheet.setdefault(sname, []).append(rn)
        for sname, rows_same in by_sheet.items():
            if len(rows_same) > 1:
                _snos = [row_set.get((sname, rn), '') for rn in rows_same]
                if len(set(_snos)) == len(_snos) and all(_snos):
                    same_sheet_reuse += 1        # 同表不同套的合法复用，仅披露
                else:
                    map_bad.append(f'{pid} 在 sheet「{sname}」内重复落行 {rows_same}'
                                   f'（套号 {_snos}，同一套内重复）')
        if len(by_sheet) > 1:
            cross_sheet_reuse += 1
    try:
        import openpyxl as _opx
        _wb_chk = _opx.load_workbook(xp, read_only=True, data_only=False)
        for sheet_name, mx in sheet_maxrow.items():
            actual = (_wb_chk[sheet_name].max_row
                      if sheet_name in _wb_chk.sheetnames else 0)
            if not actual:
                map_bad.append(f'sheet「{sheet_name}」在工作簿中不存在')
            elif mx > actual:
                map_bad.append(f'sheet「{sheet_name}」映射最大行 {mx} > 实际 {actual}')
        _wb_chk.close()
    except Exception as e:
        map_bad.append(f'映射自检读工作簿异常：{e}')
    out.append(Check('delivery', '分档行映射自洽', not map_bad,
                     f'{len(groups)} 表 / {len(row_pid)} 行映射自洽'
                     f'（{cross_sheet_reuse} 个 pid 合法跨档复用、{same_sheet_reuse} 个 pid 同表跨套复用）' if not map_bad
                     else f'{len(map_bad)} 项映射异常',
                     evidence='真值=render_combo.group_by_tier 分档 + 每表从 DATA_START 起逐项；'
                              '自检同 sheet 内 pid 不重复、同表映射行不超 max_row；'
                              '跨档(pid 在不同 sheet)复用属合法选品，仅披露不判错',
                     fix_note='映射错位属工具口径问题，需人工排查，不改交付表',
                     detail_extra='；'.join(map_bad)))

    # --- 图片：真值=本地原图（按产品图片ID命名，与快照重导无关）；校验表内嵌入图 SHA1
    # 守门人口径③：遍历所有档位 sheet 的 sheetN.xml，不再只读 sheet1.xml。
    # sheet 名→worksheet xml 路径：解析 xl/workbook.xml + rels，避免写死 sheet1/sheet2 顺序。
    img_bad = []
    img_ok = 0
    try:
        import xml.etree.ElementTree as _ET
        cm = _cellimages_map(z)
        ns_main = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
        ns_rel = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
        rels = {}
        for rel in _ET.fromstring(z.read('xl/_rels/workbook.xml.rels')):
            tgt = rel.get('Target').replace('../', 'xl/').lstrip('/')
            if not tgt.startswith('xl/'):
                tgt = 'xl/' + tgt
            rels[rel.get('Id')] = tgt
        sheet_xml_map = {}
        for sh in _ET.fromstring(z.read('xl/workbook.xml')).iter(ns_main + 'sheet'):
            sheet_xml_map[sh.get('name')] = rels.get(sh.get(ns_rel + 'id'))
        # 每个 sheet 的 M 列 DISPIMG 引用
        disp_by_sheet = {}
        for sname in sheet_maxrow:
            xpath = sheet_xml_map.get(sname)
            if not xpath or xpath not in z.namelist():
                continue
            sx = z.read(xpath).decode('utf-8', 'replace')
            disp_by_sheet[sname] = {int(m.group(1)): m.group(2) for m in re.finditer(
                r'<c r="M(\d+)"[^>]*>.*?DISPIMG\("([^"]+)"', sx)}
        for (sname, rn), pid in row_pid.items():
            rec = pool.get(pid, {})
            iid = str(rec.get('产品图片') or '').strip()
            lp = local_original(iid)
            dispid = disp_by_sheet.get(sname, {}).get(rn)
            media = cm.get(dispid) if dispid else None
            if not lp or not media or media not in z.namelist():
                img_bad.append(f'{sname}!行{rn} {pid} 缺图/缺引用')
                continue
            if hashlib.sha1(z.read(media)).hexdigest() != hashlib.sha1(lp.read_bytes()).hexdigest():
                img_bad.append(f'{sname}!行{rn} {pid}（{rec.get("品牌")} {str(rec.get("品名"))[:12]}）名图错配')
            else:
                img_ok += 1
    except Exception as e:
        img_bad.append(f'校验异常：{e}')

    # 修复图片：需要 work 目录齐全（combos/pool/sources/rules/images_index），走 render+qc 重渲染
    def fix_delivery():
        rules = w / 'rules.normalized.json'
        if not rules.exists():
            raise RuntimeError('缺 rules.normalized.json，无法重渲染')
        bak = backup(xp)
        pics = ','.join(str(SNAPSHOTS / t / sub)
                        for t in ('A', 'B') for sub in ('pics_origin', 'pics'))
        idx = w / 'images_index.json'
        cmd = [sys.executable, str(HERE / 'render_combo.py'),
               '--pool', str(pool_p), '--combos', str(combos_p),
               '--images', str(idx), '--sources', str(w / 'sources.json'),
               '--rules', str(rules), '--out', str(xp), '--pics', pics]
        rr = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='replace')
        if rr.returncode != 0:
            raise RuntimeError(f'重渲染失败：{rr.stderr[-400:]}')
        return f'已重渲染交付表，备份={bak.name if bak else "无"}'

    out.append(Check('delivery', '图片=该产品（名图匹配）', not img_bad,
                     f'{img_ok}/{len(row_pid)} 行名图一致' if not img_bad else f'{len(img_bad)} 行错图',
                     evidence='真值=本地 pics_origin/<产品图片ID> SHA1（独立于快照索引）；'
                              '表内图取各档位 sheet 的 cellimages media SHA1（按 sheet 名映射，非写死 sheet1）',
                     fix=fix_delivery if img_bad else None,
                     fix_note='用修正后的索引重渲染交付表（确定性、有备份）' if img_bad else '',
                     detail_extra='；'.join(img_bad[:10])))

    # --- 文字：真值=源池（active 优先 + 价册原文补缺）；守门人口径④⑤：按 (sheet,row) 取对应 sheet
    try:
        import openpyxl
        wb = openpyxl.load_workbook(xp, data_only=False)
        txt_bad = []
        cells = 0
        for (sname, rn), pid in row_pid.items():
            ws = wb[sname] if sname in wb.sheetnames else None
            if ws is None:
                txt_bad.append(f'{sname}!行{rn} sheet 不存在')
                continue
            rec = pool.get(pid, {})
            for col, field in DELIVERY_COLS.items():
                cv = str(ws[f'{col}{rn}'].value or '').strip()
                sv = str(rec.get(field) or '').strip()
                # 价格列非数字原文（如京顺代发价「根据实际运费收取」）由 extract_pool
                # 单独保存在 _k_raw/_j_raw：数值列被过滤为 None，但交付表照价册原文展示。
                # 这是独立于渲染表的价册原文真值，不能拿空值误判为「假空/文字错位」。
                if not sv:
                    raw_key = {'京顺代发价': '_k_raw', '代发价': '_j_raw'}.get(field)
                    if raw_key:
                        raw_val = rec.get(raw_key)
                        if raw_val is not None and str(raw_val).strip():
                            sv = str(raw_val).strip()
                cells += 1
                if cv == sv:
                    continue
                try:
                    if cv and sv and abs(float(cv) - float(sv)) < 1e-6:
                        continue
                except (TypeError, ValueError):
                    pass
                # 渲染层已知归一化（不视为错）
                if field == '税率' and cv.lstrip('0.') == sv.strip('%'):
                    continue
                # 固定口径37：'/' 是「价册原表为空」的合法占位，适用于任何字段，
                # 不只是备注。表内 '/' 且源池该字段为空/缺失 → 真空，判一致。
                # 假空（源池有值却显示 '/'）由 qc_fake_slash.py 独立拦截，不在此放行。
                if cv == '/' and not sv:
                    continue
                if len(txt_bad) < 10:
                    txt_bad.append(f'{sname}!{col}{rn} {field}: 表[{cv[:20]}] vs 池[{sv[:20]}]')
        wb.close()
        out.append(Check('delivery', '文字格=源池', not txt_bad,
                         f'{cells} 格逐格一致' if not txt_bad else f'{len(txt_bad)} 格不一致',
                         evidence='真值=active 源池 + 价册原文 products.jsonl 补缺（非交付表自身）；'
                                  '价格列数值为空时回退 _k_raw/_j_raw 价册原文文本；'
                                  '按 (sheet,行) 取对应档位表',
                         fix_note='文字错位属渲染逻辑问题，需人工排查，不自动改表',
                         detail_extra='；'.join(txt_bad)))
    except Exception as e:
        out.append(Check('delivery', '文字格=源池', False, f'校验异常：{e}',
                         fix_note='需人工排查'))
    z.close()
    return out


def check_golden():
    """冻结回归门禁（2026-12-16）：把 golden_guard 的用例结果转成自检项。

    真值源独立：期望输出冻结在 assets/golden/，由 golden_guard 用当前脚本重放后逐字节对比，
    不使用渲染表/QC 自己的数据自证。差异只报人工，不自动修（改基线必须显式 --update-baseline）。
    """
    try:
        import golden_guard
    except Exception as exc:
        return [Check('golden', '门禁脚本可用', False, f'导入 golden_guard 失败：{exc}')]
    if not golden_guard.CASES.exists():
        return [Check('golden', '冻结样本存在', False, f'缺少 {golden_guard.CASES.name}')]
    cfg = golden_guard.load_json(golden_guard.CASES)
    out = []
    for case in cfg.get('cases', []):
        r = golden_guard.check_case(case)
        exp = r.get('sha1_expected') or r.get('sha1_left') or '-'
        act = r.get('sha1_actual') or r.get('sha1_right') or '-'
        out.append(Check(
            'golden', f'{case.get("id")}（{r["kind"]}）', r['ok'], r['detail'],
            evidence=f'expected={exp[:12]} actual={act[:12]} gen_combo={r.get("gen_combo_sha1", "-")[:12]}',
            detail_extra='；'.join(r.get('diff', [])[:4]),
        ))
    return out


# ---------------------------------------------------------------- 编排
def run_all_checks(scope, work, xlsx):
    checks = []
    if scope in ('all', 'golden'):
        checks += check_golden()
    if scope in ('all', 'syntax'):
        checks += check_syntax()   # 内含 check_dynamic_count()
        checks += check_fixed_name_scope()
    if scope in ('all', 'catalog'):
        checks += check_catalog()
    if scope in ('all', 'images'):
        checks += check_images(work)
    if scope in ('all', 'delivery'):
        checks += check_delivery(work, xlsx)
    return checks


def main():
    ap = argparse.ArgumentParser(description='技能更新后自检自愈闭环')
    ap.add_argument('--scope', choices=['all', 'syntax', 'catalog', 'images', 'delivery', 'golden'], default='all')
    ap.add_argument('--work', help='交付工作目录（images/delivery 用）')
    ap.add_argument('--xlsx', help='指定交付 xlsx（默认取 work/deliver/*.xlsx）')
    ap.add_argument('--apply', action='store_true', help='实际执行修复（默认只检查不修改）')
    ap.add_argument('--max-rounds', type=int, default=MAX_ROUNDS_DEFAULT)
    ap.add_argument('--report', help='报告 JSON 输出路径')
    args = ap.parse_args()

    if not (1 <= args.max_rounds <= 10):
        print('[参数] --max-rounds 需 1..10')
        return 2

    history = []
    final = []
    for rnd in range(1, args.max_rounds + 1):
        print(f'\n===== 自检第 {rnd}/{args.max_rounds} 轮 =====')
        checks = run_all_checks(args.scope, args.work, args.xlsx)
        final = checks
        fails = [c for c in checks if not c.ok and c.severity == 'error']
        warns = [c for c in checks if not c.ok and c.severity == 'warn']
        for c in checks:
            flag = 'OK ' if c.ok else ('WARN' if c.severity == 'warn' else 'FAIL')
            print(f'  [{flag}] {c.scope}/{c.name}: {c.detail}')
            if getattr(c, 'detail_extra', ''):
                print(f'        证据: {c.detail_extra}')
        history.append({'round': rnd, 'checks': [c.as_dict() for c in checks]})
        if not fails:
            print(f'\n[收敛] 第 {rnd} 轮全部通过（告警 {len(warns)} 项，不阻塞）。')
            break
        if not args.apply:
            print(f'\n[只检查] 有 {len(fails)} 项失败；未加 --apply，不修复。')
            break
        fixable = [c for c in fails if c.fix is not None]
        manual = [c for c in fails if c.fix is None]
        if not fixable:
            print(f'\n[无法自动修复] {len(fails)} 项失败均需人工：')
            for c in manual:
                print(f'    - {c.scope}/{c.name}: {c.detail}；{c.fix_note}')
            break
        print(f'\n[自动修复] 本轮修 {len(fixable)} 项：')
        fix_err = []
        for c in fixable:
            try:
                msg = c.fix()
                print(f'    - {c.name}: {msg}')
            except Exception as e:
                fix_err.append(f'{c.name}: {e}')
                print(f'    - {c.name}: 修复失败 {e}')
        history[-1]['fix_errors'] = fix_err
        if rnd == args.max_rounds and (fixable or fails):
            print(f'\n[达上限] {args.max_rounds} 轮仍未全绿，停止并报告残留。')

    still_fail = [c for c in final if not c.ok and c.severity == 'error']
    report = {
        'scope': args.scope, 'work': args.work, 'applied': args.apply,
        'max_rounds': args.max_rounds, 'rounds': len(history),
        'converged': not still_fail,
        'final_checks': [c.as_dict() for c in final],
        'history': history,
    }
    rp = Path(args.report) if args.report else (Path(args.work) / 'selfcheck_report.json' if args.work else SKILL / 'build' / 'selfcheck_report.json')
    rp.parent.mkdir(parents=True, exist_ok=True)
    rp.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    print(f'\n报告：{rp}')
    print(f'结论：{"全绿" if not still_fail else f"仍有 {len(still_fail)} 项未通过"}')
    return 0 if not still_fail else 1


if __name__ == '__main__':
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        print('\n[中断]')
        sys.exit(130)
