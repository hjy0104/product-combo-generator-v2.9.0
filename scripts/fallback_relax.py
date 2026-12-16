# -*- coding: utf-8 -*-
"""降级放宽阶梯（fallback relax ladder，2026-12-11）。

背景：66 元集采任务出现 0 套——槽位品类条件没覆盖（茶/饮料/方便食品卤味）、
槽位 max_price 挡掉大量礼盒、gift_only 全礼盒口径太严、sum_max 硬顶（用户实际
容忍约 +6%）。用户拍板：实出不足配额（含 0 套）时自动逐级放宽、每级重新枚举、
补齐即停；阶梯走完仍不足则按原 shortfall 行为退出并输出诊断。

阶梯（顺序固定，每级只动一类）：
  L1  品类覆盖自检：对 0 候选的槽位，扫描同场景簇内能命中的相邻大类/品名词
      （茶、软饮料/果汁、方便食品、品名含「卤」等）扩进槽位 any 并披露。
      已有部分候选的槽位不动。
  L2  槽位单件 max_price 上限删除（套合计 sum_max 仍封顶）。
  L3  礼品装降级：从「全套每件礼盒装」降为「每套至少 1 件礼盒装」
      （主槽=首槽仍必须礼盒装，搭配件允许普通装）；原配置非 gift_only 则跳过。
  L4  合计容差：场景 sum_max 上浮 fallback_tolerance（默认 6%）；档位市场价
      门槛（Σ市场价 ≥ 档位价×ratio）维持原值，不随放宽上浮。
  L5  双标签/定制优先从硬排序降为软加分（dual_first_sets 语义降级，置 0；
      不影响三条最高优先级）。
  L6  跨套复用（品名唯一作用域从档位缩到套内）：默认不在阶梯里，只有
      rules/CLI 显式把 "L6" 写进 fallback_ladder 才执行。
  L7  槽位四档收敛放宽（2026-12-12 起默认在阶梯里，L1-L5 走完仍缺套才触发）：
      某场景块 L1-L5 走完仍缺套、且诊断指向「收敛后最低可凑价 > 预算上限」时——
      非首槽（搭配件类槽位，index>0）解除四档收敛强制：候选排序仍按四档
      （双标签 → 仅独家 → 仅入仓/知名 → 其他），但「够件数只收敛双标签」的
      截断不再作用，允许仅入仓款（单标签）入选补位；首槽/主槽保持全量四档
      收敛不变（主件仍必须是收敛档内最优）。L7 之后不再有更高阶（阶梯走完
      仍不足则走诊断报告）。与 L5 的区别：L5 动套级 dual_first_sets 排序；
      L7 动槽位级收敛截断，两者独立。
      关闭方式：rules.other.fallback_ladder 写 "L1,L2,L3,L4,L5" 或 CLI
      --fallback-ladder L1,L2,L3,L4,L5；L7 只放宽非首槽，不触碰任何硬门槛。

铁律边界（任何一级不得触碰）：一场景一簇（L1 只扩槽位品类条件，不动 clusters）、
套内不同性质族、套内品名唯一、单件倍率 1.2~3.0、品牌白名单、售罄下架硬过滤、
rules 里用户显式写的口径（brand_tier、exclude、价格字段等）。

配置（rules.other）：fallback_relax 默认 true；fallback_ladder 默认
"L1,L2,L4,L5,L7"（2026-12-12 起 L7 入默认兜底；2026-12-16 起全局移除 L3——用户拍板禁止礼盒降级为散装，需要降级时单独发需求文字并在 rules 显式写 L3）；fallback_tolerance 默认 0.06。
CLI：--no-fallback-relax / --fallback-ladder / --fallback-tolerance（gen_combo 落进 rules.other）。
关闭时 gen 行为与改动前完全一致（回归红线）。

披露与留痕：
  * combos.meta.fallback_relax：trace 每级 {level, scene, action, before, after,
    sets_before, sets_after, sets_gained} + 每套 fallback_levels 标记 + 诊断；
  * run_pipeline 把 trace 回写进 rules.normalized.json 的 _fallback_trace；
  * render_combo 输出「降级放宽记录」段（无放宽不得出现该段，QC ⑳ 核查）；
  * QC ⑳ 降级放宽核查：放宽套逐套复算三条最高优先级与倍率/白名单/门槛照卡。
"""
import json
from pathlib import Path

DEFAULT_LADDER = 'L1,L2,L4,L5,L7'
DEFAULT_TOLERANCE = 0.06

# L1 相邻品类词表（固定口径，扫描同场景簇池内能命中的 clause 才扩进 any）：
# (标签, [候选 clause])。命中即把该 clause 原文追加进槽位 any（OR 语义，只加不减）。
L1_EXPANSIONS = [
    ('茶', ['大类 含 茶', '品名 含 茶']),
    ('饮料', ['大类 含 软饮料', '大类 含 果汁', '大类 含 饮料',
              '品名 含 果汁', '品名 含 饮料']),
    ('方便食品', ['大类 含 方便食品', '品名 含 方便食品',
                  '品名 含 方便面', '品名 含 自热', '品名 含 速食']),
    ('卤味', ['品名 含 卤']),
]


def config(o):
    """从 rules.other 读降级放宽配置（CLI 覆盖已在 gen_combo.main 落盘）。"""
    o = o or {}
    enabled = bool(o.get('fallback_relax', True))
    raw = str(o.get('fallback_ladder') or DEFAULT_LADDER)
    ladder = [x.strip().upper() for x in raw.split(',') if x.strip()]
    ladder = [x for x in ladder if x in ('L1', 'L2', 'L3', 'L4', 'L5', 'L6', 'L7')]
    # L7 语义是「L1-L5 走完仍缺套」的兜底级：无论用户写在阶梯哪个位置，
    # 一律排到末尾（L5 之后）执行。
    if 'L7' in ladder:
        ladder = [x for x in ladder if x != 'L7'] + ['L7']
    tol = o.get('fallback_tolerance')
    try:
        tol = float(tol)
    except (TypeError, ValueError):
        tol = DEFAULT_TOLERANCE
    if not 0 < tol <= 0.5:
        tol = DEFAULT_TOLERANCE
    return {'enabled': enabled, 'ladder': ladder, 'tolerance': tol}


def _num(v):
    if v is None or v == '':
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(',', '').strip())
    except ValueError:
        return None


# ---------------- L1：品类覆盖自检 ----------------
def expand_slots(slots, pool, field, rules):
    """对 0 候选的槽位扫描相邻品类 clause，命中的追加进 slot['any']（原地改写）。

    返回 trace 记录列表（每个真正扩了的槽位一条）：{slot, added, after}。
    已有部分候选的槽位不动；扩完仍 0 候选的槽位也留痕（after=0）。
    只扩槽位品类条件（any），绝不改 clusters / match / exclude——
    「一场景一簇」铁律不动。
    """
    from gen_combo import slot_rows, match_clause          # 调用时 gen_combo 已装载
    out = []
    for slot in slots or []:
        rows0 = slot_rows(pool, slot, field, rules)
        if rows0:
            continue                                       # 已有候选的槽位不动
        added = []
        for _label, clauses in L1_EXPANSIONS:
            for clause in clauses:
                if clause in (slot.get('any') or []):
                    continue
                hits = [r for r in pool if match_clause(r, clause)]
                if hits:
                    slot.setdefault('any', []).append(clause)
                    added.append(clause)
        if not added:
            continue
        after = slot_rows(pool, slot, field, rules)
        out.append({'slot': str(slot.get('name') or ''), 'added': added,
                    'after': len(after)})
    return out


# ---------------- L3：礼品装降级 ----------------
def gift_state(rules, blk):
    """判定该场景块的礼品装口径形态（other 按全局+块级合并，与 block_rules 一致）：
    'global'  = 全局 gift_only 一刀切（装型模式未启用）
    'slot'    = 装型模式（pack_type）下有礼盒槽
    'off'     = 原配置非 gift_only（本级跳过）
    """
    o = {**(rules.get('other') or {}), **(blk.get('other') or {})}
    gift_only = bool(o.get('gift_only'))
    from gen_combo import pack_type_active, slot_pack_type
    pack_active = pack_type_active(rules)
    gift_slots = [i for i, s in enumerate(blk.get('slots') or [])
                  if slot_pack_type(s) == 'gift']
    if pack_active:
        if gift_only or gift_slots:
            return 'slot', gift_slots
        return 'off', []
    if gift_only:
        return 'global', []
    return 'off', []


def apply_gift_downgrade(rules, blk, entry):
    """L3：全套每件礼盒装 → 每套至少 1 件礼盒装（主槽=首槽仍必须礼盒装）。

    slot 形态：非首槽 pack_type gift → any（留痕）；global 形态：换用未过
    gift 过滤的兜底池（由 gen 侧 base_nogift_fn 提供）。返回 True=已改写。
    """
    state, _gift_slots = gift_state(rules, blk)
    if state == 'off':
        entry['action'] = '跳过（原配置非 gift_only，无需降级）'
        entry['before'] = entry['after'] = ''
        return False
    blk['_fb_gift_downgraded'] = True
    changed = {}
    if state == 'slot':
        for i, sl in enumerate(blk.get('slots') or []):
            if i > 0 and str(sl.get('pack_type') or '').lower() == 'gift':
                changed[str(sl.get('name') or '')] = 'gift'
                sl['pack_type'] = 'any'
        entry['action'] = ('礼品装降级：搭配件槽 pack_type gift→any，'
                           '主槽仍礼盒装（每套至少 1 件礼盒）')
    else:
        entry['action'] = ('礼品装降级：关闭全局 gift_only 一刀切，改枚举层'
                           '「每套至少 1 件礼盒、主槽全礼盒」硬校验')
    entry['before'] = '每件礼盒装'
    entry['after'] = {'min_gift': 1, 'gift_slots': [0], 'slots': changed or None}
    return True


def fb_pack_for(blk):
    """L3 生效的块返回枚举层硬校验参数；其余返回 None（逐字节不变）。

    生效参数同时按场景名汇总进 combos.meta.fallback_relax.gift_pack
    （min_gift + gift_slots 配置序 + slot_names），QC 礼品装检查从同一份
    生效配置推导——降级场景改判「每套礼盒装 ≥ min_gift 且指定礼盒槽全礼盒」，
    未降级场景保持「每件必须礼盒」原判（2026-12-11 单一数据源，防口径分裂）。
    """
    if not blk.get('_fb_gift_downgraded'):
        return None
    return {'min_gift': 1, 'gift_slots': [0]}


# ---------------- L4：合计容差（Σ市场价门槛维持原值） ----------------
def apply_tolerance(blk, tol, entry):
    """场景 sum_max 上浮 tol；档位市场价门槛记下原档位价，派生时维持原值。"""
    p = blk.get('price') or {}
    before = _num(p.get('sum_max'))
    if before is None or before > 1e8:
        entry['action'] = '跳过（无限预算，无需容差）'
        entry['before'] = entry['after'] = ''
        return False
    after = round(before * (1.0 + float(tol)), 2)
    p['sum_max'] = after
    p['_fb_mst_floor'] = before          # block_rules 派生后由 fix_mst_floor 复原门槛
    entry['action'] = '合计容差：场景 sum_max 上浮 %.0f%%（Σ市场价门槛维持原值）' % (tol * 100)
    entry['before'] = before
    entry['after'] = after
    return True


def fix_mst_floor(blk, sub):
    """block_rules 派生档位市场价门槛后，把门槛复原到放宽前的档位价（只回填不改语义）。"""
    orig = (blk.get('price') or {}).get('_fb_mst_floor')
    if orig is None:
        return
    sp = sub.get('price') or {}
    mst = sp.get('_market_sum_tier') or {}
    if not mst.get('enabled'):
        return
    ratio = float(mst.get('ratio') or 0)
    floor = round(float(orig) * ratio, 2)
    hand = _num(mst.get('hand_min')) or 0
    sp['market_sum_min'] = max(hand, floor)
    mst['tier_price'] = float(orig)
    mst['floor'] = floor
    mst['effective'] = round(sp['market_sum_min'], 2)
    mst['fb_kept_original'] = True


# ---------------- L5 / L6：挑选层语义降级 ----------------
def apply_dual_soft(o, entry):
    """L5：dual_first_sets（前 N 套全双标签硬排序）降为软加分（置 0）。"""
    cur = int(_num(o.get('dual_first_sets')) or 0)
    if cur <= 0:
        entry['action'] = '跳过（dual_first_sets 已为 0，无硬排序可降）'
        entry['before'] = entry['after'] = ''
        return False
    o['dual_first_sets'] = 0
    entry['action'] = '双标签硬排序降为软加分（dual_first_sets %d → 0，' \
                      '四档优先照卡、三条最高优先级不受影响）' % cur
    entry['before'] = cur
    entry['after'] = 0
    return True


def apply_name_scope(o, entry):
    """L6（默认关，须显式授权）：跨套品名唯一作用域从档位缩到套内。"""
    if not o.get('name_unique_across_sets', True):
        entry['action'] = '跳过（跨套品名唯一本就未启用）'
        entry['before'] = entry['after'] = ''
        return False
    o['name_unique_across_sets'] = False
    entry['action'] = '跨套复用：品名唯一作用域从档位缩到套内（套内品名唯一照卡）'
    entry['before'] = str(o.get('name_unique_scope') or 'auto')
    entry['after'] = '套内'
    return True


# ---------------- L7：槽位四档收敛放宽（默认关，须显式授权） ----------------
def apply_slot_relax(blk, res, entry):
    """L7：非首槽（搭配件类槽位，index>0）解除四档收敛强制。

    只打槽位级标记 _fb_l7_relax，slot_candidates 见标记后跳过「够件数只收敛
    双标签」的截断（候选排序仍按四档优先，不放弃优先级）；首槽/主槽不标记、
    保持全量四档收敛不变。多主槽场景按现有首槽定义（slots[0]）。
    entry['before'] 记放宽前各槽收敛状态与候选款数（含收敛前后款数），
    entry['after'] 由 run_fallback_ladder 在重枚举后回填。
    返回 True=已改写（需要重枚举）。
    """
    slots = blk.get('slots') or []
    if len(slots) <= 1:
        entry['action'] = '跳过（单槽位场景，无非首槽可放宽）'
        entry['before'] = entry['after'] = ''
        return False
    released = []
    for i, sl in enumerate(slots):
        if i > 0:
            sl['_fb_l7_relax'] = True
            released.append(str(sl.get('name') or ''))
    blk['_fb_l7_relaxed'] = True
    before = {}
    for sl in (res.get('slots') or []):
        before[str(sl.get('name') or '')] = {
            'narrowed': bool(sl.get('mark_narrowed')),
            'cands': int(sl.get('n_cands') or 0)}
    entry['action'] = ('槽位收敛放宽：非首槽解除四档收敛强制，仅入仓/知名款'
                       '可入选补位（候选排序仍按四档优先、top-N 外按预算追加'
                       '低价补位款；首槽/主槽保持全量四档收敛不变）')
    entry['before'] = before
    entry['after'] = ''
    entry['_l7_released'] = released
    return True


# ---------------- 诊断（走完阶梯仍不足） ----------------
def diagnose(results, shorts, ladder, block_levels):
    """阶梯走完仍有缺口：点名卡在哪一级、哪个槽、各层过滤砍掉多少候选。"""
    parts = []
    done = '、'.join(ladder) or '无'
    for bi, res in shorts:
        blk = res['block']
        got = res.get('_fb_got') or 0
        quota = int(res.get('quota') or 0)
        st = res.get('stats') or {}
        slot_txt = '；'.join(
            '槽位「%s」内部组合 %d 个' % (s.get('name'), len(s.get('units') or []))
            for s in res.get('slots') or [])
        filt = ('、'.join('%s %d' % (k, st[k]) for k in
                          ('price_range', 'ratio', 'brand_dup', 'nature_dup',
                           'scene_mix', 'item_count', 'market_sum_tier')
                          if st.get(k)))
        parts.append(
            '场景「%s」配额 %d 实出 %d｜阶梯 %s 已走完（本块实际生效 %s）｜%s｜'
            '理论可达 %s，预算 %s｜各层过滤淘汰：%s'
            % (blk.get('name') or '场景%d' % (bi + 1), quota, got, done,
               '、'.join(block_levels.get(blk.get('name') or '') or []) or '无',
               slot_txt or '（未建槽位）',
               res.get('_fb_reach') or '-', res.get('_fb_budget') or '-',
               filt or '无'))
    return '降级放宽阶梯（%s）走完仍不足：%s。铁律边界（一场景一簇/套内性质族/' \
           '套内品名唯一/倍率 1.2~3.0/品牌白名单）未放宽，请按诊断调该场景' \
           '槽位/预算或人工拍板。' % (done, '；'.join(parts))
