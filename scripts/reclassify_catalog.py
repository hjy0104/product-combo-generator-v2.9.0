# -*- coding: utf-8 -*-
"""按【品名】+【内配】重算主选品目录的商品分类、场景标签和性质族。

输入为产品池 JSONL（不是价册 xlsx），输出逐行分类素材 CSV 与统计 JSON。
不修改价格、品牌、商品编号、目录状态，也不读取/写入工作簿。
"""
import argparse
import collections
import csv
import json
import re
import unicodedata
from pathlib import Path

import nature_map
import scene_cluster
import sku_identity

VERSION = "2026-12-08.1"

# 分类 -> 性质族 -> 基础场景。分类用于查找，性质族用于同套去重，场景标签用于搭配。
CATEGORY_RULES = [
    ("糕点饼干", "烘焙面点", "休闲零食、年货待客、下午茶", [
        "阿胶糕", "糕点", "饼干", "曲奇", "蛋卷", "蛋挞", "面包", "吐司", "沙琪玛", "锅巴", "麻花",
        "月饼", "米饼", "桃酥", "泡芙", "蛋糕", "华夫", "威化", "薄脆", "炒米", "蛋黄派", "酥", "饼",
    ]),
    ("肉制品卤味", "肉制品", "休闲零食、年货待客、夜宵下酒", [
        "猪肉脯", "肉脯", "牛肉", "牛腱", "牛排", "鸭", "鸡", "烧鹅", "鹅肉", "卤", "酱鸭", "烧鸡",
        "排骨", "肉干", "肉松", "肉丸", "熟食", "休食", "猪蹄", "肘", "冷鲜",
    ]),
    ("腊味腌腊", "肉制品", "厨房刚需、年货待客、家常料理", [
        "腊味", "腊肠", "香肠", "火腿", "腊肉", "咸肉", "板鸭", "腌肉", "酱肉",
    ]),
    ("坚果炒货", "坚果炒货", "休闲零食、年货待客、下午茶", [
        "坚果", "果仁", "开心果", "夏威夷果", "碧根果", "巴旦木", "腰果", "核桃", "榛子", "松子",
        "瓜子", "南瓜子", "花生", "栗仁", "板栗", "混合果仁",
    ]),
    ("糖果巧克力", "糖果巧克力", "休闲零食、年货待客、下午茶", [
        "大白兔", "太妃糖", "奶糖", "姜糖", "巧克力", "新年糖", "梨膏糖", "棉花糖", "棒棒糖",
        "橡皮糖", "牛皮糖", "牛轧", "糖果", "软糖", "酥糖", "麻糖", "果冻", "黑巧",
    ]),
    ("蜜饯果干", "蜜饯果干", "休闲零食、年货待客、下午茶", [
        "蜜饯", "果脯", "山楂", "话梅", "陈皮", "葡萄干", "芒果干", "香蕉片", "红枣", "枣", "桂圆",
        "椰枣", "果干", "冻干水果", "草莓", "榴莲", "菠萝蜜", "火龙果", "苹果干", "杏干", "蓝莓干", "西梅", "橘子干", "果条", "果糕",
    ]),
    ("饮料果汁", "饮料", "休闲零食、年货待客、下午茶", [
        "果汁", "蔬菜汁", "橙汁", "苹果汁", "椰汁", "椰子汁", "桃汁", "山楂汁", "蓝莓汁", "西柚汁",
        "葡萄汁", "玉米汁", "椰子水", "汽水", "气泡水", "饮料", "饮品", "牛乳茶", "奶茶", "果茶", "轻果茶",
        "望山楂", "望柠檬", "柠檬水", "苏打水", "咖啡饮", "植物蛋白饮", "燕麦奶", "山泉水", "矿泉水", "杨枝甘露",
    ]),
    ("茶叶花草茶", "茶", "休闲零食、年货待客、下午茶", [
        "龙井", "红茶", "绿茶", "乌龙", "普洱", "白茶", "毛峰", "祁门", "花茶", "袋泡", "调味茶",
        "铁观音", "大红袍", "金骏眉", "茉莉", "猴魁", "瓜片", "银针", "茶叶", "九曲红梅", "碧螺春",
    ]),
    ("咖啡", "咖啡", "休闲零食、下午茶、办公室福利", [
        "咖啡豆", "挂耳", "咖啡粉", "速溶咖啡", "冷萃", "浓缩咖啡", "黑咖啡", "咖啡液", "冻干咖啡",
    ]),
    ("牛奶乳品", "乳制品", "早餐营养、休闲零食、礼赠", [
        "牛奶", "纯牛奶", "全脂", "脱脂", "酸奶", "奶粉", "奶酪", "芝士", "奶片", "羊奶", "娟姗", "高钙",
    ]),
    ("蛋品", "蛋品", "早餐营养、厨房刚需", [
        "鸡蛋", "咸蛋", "皮蛋", "鸭蛋", "松花蛋", "鹅蛋", "鹌鹑蛋", "鲜蛋", "蛋液", "可生食", "溏心蛋", "卤蛋",
    ]),
    ("水产海味", "水产", "厨房刚需、家常料理、礼赠", [
        "海参", "辽参", "花胶", "鱼胶", "鱼翅", "鱼片", "鳕鱼", "黄鱼", "鳗", "带鱼", "虾", "蟹",
        "扇贝", "鲍", "瑶柱", "干贝", "海带", "裙带菜", "紫菜", "鱿鱼", "墨鱼", "蛤", "蚝", "海蜇",
        "海藻", "海鲜", "水产", "鱼",
    ]),
    ("菌菇山珍", "食用菌干货", "厨房刚需、家常料理、礼赠", [
        "香菇", "菌", "木耳", "银耳", "竹荪", "蘑菇", "松茸", "牛肝菌", "山珍", "笋干", "黄花菜", "百合",
        "莲子", "雪耳", "花菇", "白莲",
    ]),
    ("滋补养生", "滋补养生", "滋补养生、礼赠", [
        "燕窝", "阿胶", "人参", "西洋参", "高丽参", "花旗参", "枸杞", "黄芪", "石斛", "当归", "鹿茸",
        "雪燕", "桃胶", "皂角米", "灵芝", "虫草", "药膳", "龟苓膏", "熟地", "川贝", "胶原", "滋补", "黄精",
    ]),
    ("冲调粥羹", "冲调粥羹", "早餐营养、休闲零食", [
        "粥", "羹", "糊", "米稀", "藕粉", "芝麻糊", "豆浆粉", "浓汤", "冲调", "八珍粉", "山药粉", "七白粉", "麦乳精",
    ]),
    ("方便速食", "方便速食", "夜宵加餐、便携", [
        "方便面", "自热", "速食", "米线", "螺蛳粉", "拌面", "自嗨", "即食面", "速冻", "羊蝎子", "羊排", "筋头巴脑",
    ]),
    ("大米", "大米", "厨房刚需、家庭囤货", [
        "大米", "香米", "稻花香", "胚芽米", "珍珠米", "长粒香", "五常", "盘锦", "响水",
    ]),
    ("面粉挂面", "面粉挂面", "厨房刚需、早餐营养", [
        "面粉", "麦芯粉", "雪花粉", "挂面", "切面", "龙须面", "意面", "淀粉", "年糕", "粉丝", "粉条", "麦芯", "面条", "半干面",
    ]),
    ("杂粮谷物", "杂粮玉米", "厨房刚需、早餐营养、家庭囤货", [
        "杂粮", "燕麦", "麦片", "小米", "玉米", "糯米", "糙米", "荞麦", "黑米", "紫米", "高粱", "藜麦", "豆类", "八宝",
    ]),
    ("食用油", "食用油", "厨房刚需、家庭囤货", [
        "植物油", "食用植物油脂", "橄榄油", "花生油", "玉米油", "菜籽油", "葵花籽油", "葵花油", "山茶油",
        "亚麻籽油", "核桃油", "调和油", "稻米油", "初榨", "食用油", "甘油二酯油", "牛油果油", "紫苏籽油",
    ]),
    ("调味品", "调味品", "厨房刚需、家常料理", [
        "酱油", "蚝油", "食醋", "香醋", "陈醋", "调味", "酱料", "料酒", "鸡精", "味精", "食盐", "香油", "麻油",
        "豆瓣", "番茄酱", "松鲜鲜",
    ]),
    ("糖蜂蜜", "糖蜜", "早餐营养、厨房刚需", [
        "红糖", "白糖", "冰糖", "蜂蜜", "黑糖", "砂糖", "糖浆", "蜂王浆",
    ]),
    ("豆制品", "豆制品", "厨房刚需、家常料理", [
        "豆干", "豆腐", "腐竹", "素鸡", "豆皮", "豆浆", "豆花", "腐乳",
    ]),
    ("蔬菜酱菜", "蔬菜酱菜", "厨房刚需、家常料理", [
        "雪菜", "榨菜", "笋", "大头菜", "烤麸", "泡菜", "酱菜", "蔬菜", "酸菜", "蕨菜", "酸豆角", "梅干菜",
    ]),
    ("水果生鲜", "水果生鲜", "厨房刚需、礼赠", [
        "水果", "沃柑", "火龙果", "耙耙柑", "香梨", "蓝莓", "苹果", "甜橙", "金桔",
    ]),
]

# 高优先级纠正：食品真实属性优先于“滋补/水产”等原料名。
OVERRIDES = [
    (("羹",), "冲调粥羹", "成品形态为羹，优先于百合等配料词"),
    (("阿胶糕",), "糕点饼干", "阿胶糕是糕点形态，按食品真实属性归糕点，不因含阿胶归滋补"),
    (("花胶粥", "花胶羹", "燕窝粥", "燕窝羹"), "冲调粥羹", "花胶/燕窝为粥羹配料，成品形态为粥羹"),
    (("猪肉脯", "牛肉脯", "肉脯"), "肉制品卤味", "肉脯为肉制品，不因焙烤工艺归糕点"),
    (("燕麦奶", "花生奶", "核桃奶"), "饮料果汁", "植物蛋白/谷物饮品按饮料归类"),
    (("即食花胶", "花胶礼盒", "花胶冻"), "滋补养生", "即食花胶为滋补食品形态；原料花胶仍归水产海味"),
    (("植物油", "食用油", "甘油二酯油", "亚麻籽油", "牛油果油", "紫苏籽油", "橄榄油", "菜籽油", "葵花籽油", "山茶油", "调和油", "稻米油", "花生油", "核桃油", "玉米油", "玉米胚芽油"), "食用油", "名称已明确为食用油，不因含花生/核桃/玉米等油料作物误归坚果/杂粮（2026-12-08补4词，含玉米胚芽油）"),
    (("鸡蛋", "鸭蛋", "鹅蛋", "鹌鹑蛋", "咸蛋", "皮蛋", "松花蛋", "卤蛋"), "蛋品", "蛋类食品优先于其中鸡/鸭等原料词"),
    (("果蔬汁", "望山楂", "望柠檬"), "饮料果汁", "成品为果蔬汁/风味饮料，不按水果或山楂干归类"),
    (("滋养礼盒", "养生礼盒", "滋补礼盒"), "滋补养生", "礼盒名称明确为滋养/养生/滋补用途"),
    (("豆浆豆",), "杂粮谷物", "豆浆豆为原料豆，不是成品豆浆或豆制品"),
    # 2026-12-08 标签修复：原料/口味词抢先命中纠正。用品牌剥离后的精确品名子串，
    # 不用泛化词（如「酸奶」「粥」「茶」），避免误伤同类正确款。每条命中已逐一核验。
    (("陈皮姜米茶", "陈皮白茶", "陈皮黄芪茶", "人参桂圆红枣枸杞茶", "陈皮祁门红茶", "阿胶桂圆玫瑰花茶", "党参酸枣仁晚安茶"), "茶叶花草茶", "代用/花草茶成品，价册大类为茶，陈皮/枸杞/桂圆/红枣为配料词抢先"),
    (("板栗芡实粥", "红枣燕麦小米粥", "阿胶枸杞红枣滋气粥"), "冲调粥羹", "成品为粥/羹，板栗/红枣/阿胶为配料词抢先"),
    (("蟹田",), "大米", "蟹田为产地词，成品为大米，不因含蟹误归水产"),
    (("茉莉香米",), "大米", "茉莉为香型词，成品为大米，不因含茉莉误归茶叶"),
    (("草莓酸奶200",), "牛奶乳品", "成品为酸奶乳制品，草莓为口味词抢先"),
    (("小黄鱼", "带鱼", "黄鱼"), "水产海味", "成品为水产，酥/香为工艺口味词抢先"),
]

MIXED_NAME_WORDS = (
    "零食礼盒", "食品礼盒", "大礼包", "团圆礼盒", "年货礼盒", "随心礼盒", "福袋", "什锦礼盒",
    "臻选礼盒", "优选礼盒", "混合礼盒", "零食包", "休闲零食礼盒", "欢乐礼盒", "分享礼盒", "囤货礼盒",
)
GIFT_WORDS = ("礼盒", "礼袋", "提篮", "礼包", "福袋")


def norm(value):
    s = unicodedata.normalize("NFKC", str(value or ""))
    return "".join(s.split())


def split_inner(value):
    """内配逐行拆开；单行用明确分隔符拆，避免拆坏规格中的 * 和括号。"""
    text = str(value or "").replace("\r", "\n")
    parts = [x.strip() for x in text.split("\n") if x.strip()]
    if len(parts) <= 1:
        parts = [x.strip() for x in re.split(r"\s+/\s+|；|;|，|,", text) if x.strip()]
    return parts or [str(value or "/")]


INNER_KEYWORDS = {
    "糕点饼干": ["饼干", "沙琪玛", "蛋卷", "威化", "曲奇", "蛋糕", "吐司", "面包", "泡芙", "桃酥", "月饼", "米饼", "锅巴", "麻花", "薄脆", "酥性", "酥", "饼"],
    "肉制品卤味": ["牛肉", "鸡胸肉", "鸭脖", "鸭掌", "鸭翅", "鸭锁骨", "鸭腿", "鸭", "鸡", "肉干", "肉脯", "香肠", "腊肉", "腊肠", "火腿", "卤", "牛肚", "牛排", "肉松", "肉丸", "羊蝎子", "羊排", "筋头巴脑", "虾仁饼", "回锅肉"],
    "坚果炒货": ["坚果", "果仁", "开心果", "夏威夷果", "碧根果", "巴旦木", "腰果", "核桃", "榛子", "松子", "瓜子", "南瓜子", "花生", "栗仁", "板栗", "兰花豆", "蚕豆瓣", "青豆", "豌豆"],
    "糖果巧克力": ["糖果", "巧克力", "黑巧", "奶糖", "软糖", "果冻", "牛轧", "太妃糖"],
    "蜜饯果干": ["蜜饯", "果脯", "果干", "葡萄干", "提子干", "芒果干", "香蕉片", "红枣", "灰枣", "西梅", "山楂", "话梅", "陈皮", "桂圆干", "椰枣", "冻干"],
    "饮料果汁": ["果汁", "饮料", "饮品", "奶茶", "咖啡饮", "燕麦奶", "椰子水", "杨枝甘露"],
    "茶叶花草茶": ["茶叶", "乌龙", "红茶", "白茶", "绿茶", "普洱", "花茶", "九曲红梅", "碧螺春"],
    "咖啡": ["咖啡"],
    "牛奶乳品": ["牛奶", "酸奶", "奶粉", "奶酪", "芝士", "奶片"],
    "蛋品": ["鸡蛋", "咸蛋", "皮蛋", "鸭蛋", "鹌鹑蛋", "卤蛋"],
    "水产海味": ["海参", "花胶", "鱼胶", "鱼", "虾", "蟹", "鲍", "海带", "紫菜", "瑶柱", "干贝"],
    "菌菇山珍": ["香菇", "菌菇", "木耳", "银耳", "松茸", "花菇", "猴头菇", "竹荪", "山珍"],
    "滋补养生": ["燕窝", "阿胶", "人参", "西洋参", "枸杞", "黄芪", "石斛", "当归", "鹿茸", "灵芝", "虫草", "黄精", "桃胶"],
    "冲调粥羹": ["粥", "羹", "糊", "八珍粉", "山药粉", "七白粉", "麦乳精", "黑椹粉", "红颜粉", "五指毛桃茯湿粉", "谷萃双珍"],
    "方便速食": ["方便面", "自热", "米线", "螺蛳粉", "拌面", "速冻", "羊蝎子", "羊排", "筋头巴脑"],
    "大米": ["大米", "香米"],
    "面粉挂面": ["面粉", "挂面", "面条", "半干面", "意面", "粉丝", "粉条", "年糕"],
    "杂粮谷物": ["杂粮", "燕麦", "麦片", "小米", "玉米", "糯米", "糙米", "荞麦", "黑米", "紫米", "高粱", "藜麦"],
    "食用油": ["植物油", "橄榄油", "花生油", "玉米油", "菜籽油", "葵花籽油", "山茶油", "亚麻籽油", "核桃油", "调和油", "稻米油"],
    "调味品": ["酱油", "蚝油", "食醋", "香醋", "陈醋", "调味", "酱料", "料酒", "鸡精", "味精", "食盐", "香油", "麻油", "豆瓣", "番茄酱"],
    "糖蜂蜜": ["红糖", "白糖", "冰糖", "蜂蜜", "黑糖", "砂糖", "糖浆", "蜂王浆"],
    "豆制品": ["豆干", "豆腐", "腐竹", "素鸡", "豆皮", "豆浆", "豆花", "腐乳"],
    "蔬菜酱菜": ["雪菜", "榨菜", "酱菜", "泡菜", "酸菜", "梅干菜", "烤麸", "大头菜", "油焖笋", "笋"],
    "水果生鲜": ["沃柑", "火龙果", "耙耙柑", "香梨", "蓝莓", "苹果", "甜橙", "金桔"],
}


def hit_categories(text, inner=False):
    """返回文本命中的分类集合；内配识别使用更窄的成品词，避免把口味/配料当主品类。"""
    t = norm(text)
    hits = []
    for category, nature, scenes, words in CATEGORY_RULES:
        use_words = INNER_KEYWORDS.get(category, words) if inner else words
        if any(norm(w) in t for w in use_words):
            hits.append(category)
    if inner:
        # 蛋类、豆类零食和肉味饼干等按成品形态纠正。
        if any(w in t for w in ("鸡蛋", "鸭蛋", "鹅蛋", "鹌鹑蛋", "咸蛋", "皮蛋", "松花蛋", "卤蛋")):
            return ["蛋品"]
        if any(w in t for w in ("兰花豆", "蚕豆瓣", "青豆", "豌豆")):
            return ["坚果炒货"]
        if any(w in t for w in ("虾仁饼", "鸡胸肉", "鸭脖", "鸭掌", "鸭翅")):
            return ["肉制品卤味"]
        if any(w in t for w in ("粥", "羹")) and any(w in t for w in ("花胶", "燕窝")):
            return ["冲调粥羹"]
    return hits


def name_category(row, name, inner):
    # 先剥掉品牌字段，避免“松鲜鲜”等品牌名被当成调味品关键词。
    clean_name = str(name or "")
    for brand_part in re.split(r"[×xX/、]", str(row.get("品牌") or "")):
        if brand_part.strip():
            clean_name = clean_name.replace(brand_part.strip(), " ")
    nt, it = norm(clean_name), norm(inner)
    for words, category, reason in OVERRIDES:
        if any(norm(w) in nt for w in words):
            return category, "品名纠正：" + reason, "高"
    # 先看品名；没有品类词时再看内配。
    name_hits = hit_categories(clean_name)
    if name_hits:
        # 同一品名命中多个类时，取规则列表中更靠前的具体品类。
        return name_hits[0], "品名命中：" + name_hits[0], "高"
    inner_hits = hit_categories(inner, inner=True)
    if inner_hits:
        return inner_hits[0], "品名无品类词，按内配命中：" + inner_hits[0], "中"
    # 最后才用旧大类兜底；仍判不出则待复核。
    nature, src = nature_map.nature_of({"品名": name, "大类": row.get("大类")})
    if nature and nature != "未分类":
        for category, fam, scenes, words in CATEGORY_RULES:
            if fam == nature:
                return category, "品名/内配无关键词，按现有性质规则兜底：" + nature, "中"
    return "其他食品", "品名、内配及现有规则均未命中，需人工复核", "待复核"


def classify(row):
    name = str(row.get("品名") or "")
    inner = str(row.get("内配") or "/")
    parts = split_inner(inner)
    part_hits = [hit_categories(x, inner=True) for x in parts]
    inner_categories = []
    for hits in part_hits:
        if hits and hits[0] not in inner_categories:
            inner_categories.append(hits[0])
    category, basis, confidence = name_category(row, name, inner)
    explicit_mixed = any(w in name for w in MIXED_NAME_WORDS + ("山珍海味", "山珍海宴", "菌菇礼盒", "干货礼盒", "海味山珍"))
    multi_inner = len(inner_categories) >= 2 and len(parts) >= 2
    clean_name_for_generic = str(name or "")
    for brand_part in re.split(r"[×xX/、]", str(row.get("品牌") or "")):
        if brand_part.strip():
            clean_name_for_generic = clean_name_for_generic.replace(brand_part.strip(), " ")
    name_is_generic = not hit_categories(clean_name_for_generic) and not any(any(norm(w) in norm(clean_name_for_generic) for w in words) for words, _, _ in OVERRIDES)
    base = category

    if explicit_mixed or multi_inner:
        # 同族多口味仍归原分类；跨族且主类不占优势时才作为综合礼盒。
        distinct = set(inner_categories)
        component_counts = collections.Counter(hits[0] for hits in part_hits if hits)
        dominant, dominant_n = component_counts.most_common(1)[0] if component_counts else (base, 0)
        dominant_share = dominant_n / max(1, sum(component_counts.values()))
        force_treasure = any(w in name for w in ("山珍海味", "山珍海宴", "海味山珍"))
        if len(distinct) >= 2 and (base == "其他食品" or name_is_generic or force_treasure or (explicit_mixed and dominant_share < 0.6)):
            staple_cats = {"大米", "面粉挂面", "杂粮谷物", "食用油", "调味品", "豆制品", "蔬菜酱菜", "糖蜂蜜"}
            treasure_cats = {"水产海味", "菌菇山珍", "滋补养生"}
            if distinct and distinct <= staple_cats:
                category = "粮油调味礼盒"
                basis = "内配均为米面粮油/调味成分（%s），按粮油调味礼盒归类" % "、".join(inner_categories)
            elif distinct and distinct <= treasure_cats:
                category = "山珍海味礼盒"
                basis = "内配均为水产/菌菇/滋补成分（%s），按山珍海味礼盒归类" % "、".join(inner_categories)
            else:
                category = "综合食品礼盒"
                basis = "品名为综合礼盒或内配多类且无单一品类占主导（%s），按综合食品礼盒归类" % "、".join(inner_categories)
            confidence = "中"
        else:
            confidence = "中"
            basis += "；品名主类明确，内配含附属成分（%s）" % "、".join(inner_categories)
    # 2026-12-08 坚果主导礼盒铁律（生产端；与 catalog_runtime.validate_classification 同一 predicate）：
    # 内配仅坚果炒货±蜜饯果干的礼盒若标「综合食品礼盒」，会让同套两件坚果被当成异族放过
    # 同性质去重（QC 按同一标签复算也漏判）。此处按内配成分直接改判坚果炒货并重写依据，
    # 生产端与校验端同源，彻底消除脚本↔目录分歧。用性质族集合判定，不依赖品名/礼盒字样。
    _inn_natures = set()
    for _c in inner_categories:
        _r = next((x for x in CATEGORY_RULES if x[0] == _c), None)
        if _r:
            _inn_natures.add(_r[1])
    if (category == "综合食品礼盒" and _inn_natures
            and _inn_natures <= {"坚果炒货", "蜜饯果干"}
            and "坚果炒货" in _inn_natures):
        category = "坚果炒货"
        basis = "内配仅坚果炒货±蜜饯果干（%s），按坚果主导礼盒铁律复核归坚果炒货" % "、".join(inner_categories)
        confidence = "中"
    # 礼盒字样本身不能决定食品分类；上面的成分判定已优先。
    rule = next((x for x in CATEGORY_RULES if x[0] == category), None)
    if rule:
        _, nature, scenes, _ = rule
    elif category == "综合食品礼盒":
        nature, scenes = "综合食品礼盒", "休闲零食、年货待客、礼赠"
    elif category == "粮油调味礼盒":
        nature, scenes = "粮油礼盒", "厨房刚需、家庭囤货、礼赠"
    elif category == "山珍海味礼盒":
        nature, scenes = "综合食品礼盒", "厨房刚需、家常料理、礼赠"
    else:
        nature, scenes = "其他食品", "待复核"

    scene_list = [x for x in scenes.split("、") if x]
    if any(w in name for w in GIFT_WORDS):
        scene_list.append("礼品赠答")
    if category in ("综合食品礼盒", "粮油调味礼盒", "山珍海味礼盒"):
        for c in inner_categories:
            r = next((x for x in CATEGORY_RULES if x[0] == c), None)
            if r:
                for s in r[2].split("、"):
                    if s not in scene_list:
                        scene_list.append(s)
    # 稳定去重并保持可读顺序。
    scene_list = list(dict.fromkeys(scene_list))
    primary = scene_list[0] if scene_list else "待复核"
    inner_natures = []
    for c in inner_categories:
        r = next((x for x in CATEGORY_RULES if x[0] == c), None)
        if r and r[1] not in inner_natures:
            inner_natures.append(r[1])
    if category != "综合食品礼盒" and nature not in inner_natures:
        inner_natures.insert(0, nature)
    inner_natures = list(dict.fromkeys(inner_natures)) or [nature]
    if confidence == "待复核":
        review = "需复核"
    elif category in ("综合食品礼盒", "粮油调味礼盒", "山珍海味礼盒"):
        review = "已按内配复核"
    else:
        review = "已判"
    return {
        "产品分类": category,
        "主场景标签": primary,
        "场景标签": "、".join(scene_list),
        "性质族": nature,
        "内含性质族": "、".join(inner_natures),
        "分类依据": basis,
        "分类置信度": confidence,
        "复核状态": review,
        "_base_category": base,
    }


def read_jsonl(path):
    with Path(path).open(encoding="utf-8") as fh:
        return [json.loads(line) for line in fh if line.strip()]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pool", required=True)
    ap.add_argument("--out-dir", required=True)
    args = ap.parse_args()
    rows = read_jsonl(args.pool)
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    results = []
    for row in rows:
        item = {
            "商品编号": str(row.get("_pid") or ""),
            "稳定身份": str(row.get("_sku_key") or sku_identity.sku_key(row)),
            "规格": str(row.get("规格") or "/"),
            "品牌": str(row.get("品牌") or "/"),
            "品名": str(row.get("品名") or "/"),
            "内配": str(row.get("内配") or "/"),
            "原大类": str(row.get("大类") or "/"),
            "来源价册": str(row.get("_src") or "/"),
            "来源工作表": str(row.get("_sheet") or "/"),
            "来源行号": row.get("_row") or "/",
        }
        item.update(classify(row))
        results.append(item)
    fields = [
        "商品编号", "稳定身份", "规格", "品牌", "品名", "内配", "原大类", "来源价册", "来源工作表", "来源行号",
        "产品分类", "主场景标签", "场景标签", "性质族", "内含性质族", "分类依据", "分类置信度", "复核状态",
    ]
    csv_path = out_dir / "catalog_reclassify.csv"
    with csv_path.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.DictWriter(fh, fieldnames=fields, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(results)
    summary = {
        "version": VERSION,
        "total": len(results),
        "category_counts": collections.Counter(x["产品分类"] for x in results),
        "nature_counts": collections.Counter(x["性质族"] for x in results),
        "scene_counts": collections.Counter(x["主场景标签"] for x in results),
        "confidence_counts": collections.Counter(x["分类置信度"] for x in results),
        "review_counts": collections.Counter(x["复核状态"] for x in results),
        "mixed_count": sum(x["产品分类"] == "综合食品礼盒" for x in results),
        "output": str(csv_path.resolve()),
    }
    (out_dir / "catalog_reclassify_summary.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=2, default=dict), encoding="utf-8")
    print("分类完成：%d 条｜综合礼盒 %d｜待复核 %d" % (
        len(results), summary["mixed_count"], summary["confidence_counts"].get("待复核", 0)))
    print("分类分布：" + "｜".join("%s %d" % x for x in summary["category_counts"].most_common()))
    print("置信度：" + "｜".join("%s %d" % x for x in summary["confidence_counts"].most_common()))
    print("产出：%s" % csv_path.resolve())


if __name__ == "__main__":
    main()
