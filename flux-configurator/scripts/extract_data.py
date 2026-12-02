"""从 V5 Excel 模板抽取数据，生成网站可用的 dataset.json。"""
import json
from openpyxl import load_workbook

SRC = "/Users/gongjie/Documents/WorkBuddyProject/test/FLUX沉浸声_第0期数据与规则模板_V5.xlsx"
OUT = "/Users/gongjie/Documents/WorkBuddyProject/test/flux-configurator/src/data/dataset.json"

wb = load_workbook(SRC, data_only=True)


def rows_of(sheet, start=2, end=None):
    ws = wb[sheet]
    last = end or ws.max_row
    out = []
    for r in range(start, last + 1):
        vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        if all(v is None for v in vals):
            continue
        out.append(vals)
    return out


data = {}

# 场景
data["scenes"] = [
    {"id": r[1], "name": r[2], "note": r[3] or ""}
    for r in rows_of("应用场景")
]

def clean(v):
    """型号 / 等级等文本去掉首尾空格，避免模板录入空格导致绑定匹配失败。"""
    return v.strip() if isinstance(v, str) else v


# 全频扬声器：r[1]场景 r[2]型号 r[3]等级 r[4]描述 r[5]最小数量 r[6]驱动
#              r[7..9]功率/声压/阻抗 r[10]备注
data["speakers"] = [
    {
        "scene": r[1], "model": clean(r[2]), "level": clean(r[3]) or "", "desc": clean(r[4]) or "",
        "minQty": r[5], "drive": r[6],
        "powerW": r[7], "maxSpl": r[8], "impedance": r[9], "note": r[10] or "",
    }
    for r in rows_of("主扩全频扬声器")
]

# 绑定扬声器：r[1]全频 r[2]型号 r[3]等级 r[4]类别(超低/吸顶) r[5]描述 r[6]绑定方式 r[7]驱动
#              r[8..10]功率/声压/阻抗 r[11]推荐数量 r[12]数量规则 r[13]备注
data["subs"] = [
    {
        "fullRange": clean(r[1]), "model": clean(r[2]), "level": clean(r[3]) or "",
        "kind": r[4], "desc": clean(r[5]) or "",
        "bind": r[6], "drive": r[7],
        "powerW": r[8], "maxSpl": r[9], "impedance": r[10],
        "recommendQty": r[11], "qtyRule": r[12], "note": r[13] or "",
    }
    for r in rows_of("超低绑定")
]

# 功放选型：r[2]等级；r[12]适用配置（通用/商用套装）、r[13]数量规则（自动试算/手动填写）
data["amplifiers"] = [
    {
        "model": clean(r[1]), "level": clean(r[2]) or "", "channels": r[3],
        "ohm16": r[4], "ohm8": r[5], "ohm4": r[6], "ohm2": r[7],
        "bridge16": r[8], "bridge8": r[9], "bridge4": r[10], "note": r[11] or "",
        "scope": r[12] or "通用", "qtyMode": r[13] or "自动试算",
    }
    for r in rows_of("功放选型")
]

# 信号路由品牌/型号映射（按 V5 模板「产品」栏文本精确匹配）
# 模板已把每项的「产品」与「描述」拆开；此处仅负责把路由「产品」拆成品牌+型号
# 沉浸声引擎不走此映射：品牌统一为 FLUX，型号直接取「产品」栏原文（用户已确认）
BRAND_MODEL = {
    "BSS BLU-806DA": ("BSS", "BLU-806DA", True),
    "Analog Input Card": ("BSS", "Analog Input Card", True),
    "Analog Output Card": ("BSS", "Analog Output Card", True),
    "BOB2": ("BSS", "BOB2", True),
    "SoundCraft Impact": ("SoundCraft", "Impact", True),
}

AUTO_KIND = {
    "Analog Output Card": "outputCard",
    "BOB2": "bob2",
}


def split_brand_model(product):
    brand, model, confirmed = BRAND_MODEL.get(product, ("", product, False))
    return brand, model, confirmed


# 信号路由：产品=r[2]、描述=r[3]、数量规则=r[4]、约束条件=r[5]、备注=r[6]
data["routing"] = [
    {
        "plan": r[1], "product": r[2], "desc": r[3] or "",
        "qtyRule": r[4], "constraint": r[5], "note": r[6] or "",
        "brand": split_brand_model(r[2])[0],
        "model": split_brand_model(r[2])[1],
        "brandConfirmed": split_brand_model(r[2])[2],
        "autoKind": AUTO_KIND.get(r[2]),
    }
    for r in rows_of("信号路由", start=3)
]

# 引擎：产品=r[2]、描述=r[3]、数量=r[4]、备注=r[5]（数量固定不可修改）
# 用户口径：品牌统一 FLUX；型号取模板 V5「产品」栏原文；产品说明取「描述」栏
data["engines"] = [
    {
        "set": r[1], "product": r[2], "desc": r[3] or "",
        "qty": r[4], "note": r[5] or "",
        "brand": "FLUX",
        "model": r[2],
        "brandConfirmed": True,
    }
    for r in rows_of("沉浸声引擎", start=3)
]

# 规则
data["rules"] = [
    {
        "id": r[0], "step": r[1], "name": r[2], "type": r[3],
        "condition": r[4], "result": r[5], "status": r[6], "note": r[7] or "",
    }
    for r in rows_of("匹配规则表")
]

with open(OUT, "w", encoding="utf-8") as f:
    json.dump(data, f, ensure_ascii=False, indent=2)

print("written:", OUT)
for k, v in data.items():
    print(f"  {k}: {len(v)} 条")
