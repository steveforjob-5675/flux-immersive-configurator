try:
    import openpyxl
except ImportError:
    import subprocess, sys
    subprocess.check_call([sys.executable, "-m", "pip", "install", "--quiet", "openpyxl>=3.1.0"])
    import openpyxl

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter


def xl_color(css_hex: str) -> str:
    value = css_hex.removeprefix("#").upper()
    if len(value) != 6:
        raise ValueError(f"Expected #RRGGBB, got: {css_hex}")
    return "FF" + value


XL_PRIMARY = xl_color("#4472C4")
XL_PRIMARY_DARK = xl_color("#2F5597")
XL_HEADER_TEXT = xl_color("#FFFFFF")
XL_INPUT = xl_color("#D9E2F3")
XL_LIGHT = xl_color("#F2F6FC")
XL_BORDER = xl_color("#BFBFBF")
XL_TEXT = xl_color("#1A1A1A")
XL_MUTED = xl_color("#595959")
XL_RED_FILL = xl_color("#FFC7CE")
XL_RED_TEXT = xl_color("#9C0006")
XL_YELLOW_FILL = xl_color("#FFEB9C")
XL_YELLOW_TEXT = xl_color("#9C6500")
XL_GREEN_FILL = xl_color("#C6EFCE")
XL_GREEN_TEXT = xl_color("#006100")
XL_GRAY_FILL = xl_color("#E7E6E6")

thin = Side(style="thin", color=XL_BORDER)
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

HEAD_FILL = PatternFill("solid", fgColor=XL_PRIMARY)
HEAD_FONT = Font(name="Microsoft YaHei", size=10, bold=True, color=XL_HEADER_TEXT)
TITLE_FONT = Font(name="Microsoft YaHei", size=14, bold=True, color=XL_HEADER_TEXT)
SUB_FONT = Font(name="Microsoft YaHei", size=10, color=XL_HEADER_TEXT)
BODY_FONT = Font(name="Microsoft YaHei", size=10, color=XL_TEXT)
NOTE_FONT = Font(name="Microsoft YaHei", size=10, color=XL_MUTED)
INPUT_FILL = PatternFill("solid", fgColor=XL_INPUT)
LIGHT_FILL = PatternFill("solid", fgColor=XL_LIGHT)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)

wb = Workbook()
wb.properties.title = "Harman配单_第0期数据与规则模板"


def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEAD_FILL
        cell.font = HEAD_FONT
        cell.alignment = CENTER
        cell.border = BORDER
    ws.row_dimensions[row].height = 30


def add_comment(cell, text):
    cm = Comment(text, "配单系统")
    cm.width = 260
    cm.height = 120
    cell.comment = cm


def apply_body_style(ws, r, ncols, input_cols=None, wrap_cols=None):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=r, column=c)
        cell.font = BODY_FONT
        cell.border = BORDER
        cell.alignment = CENTER
        if input_cols and c in input_cols:
            cell.fill = INPUT_FILL
        if wrap_cols and c in wrap_cols:
            cell.alignment = LEFT
    ws.row_dimensions[r].height = 22


# ============================================================
# Sheet 1: 使用说明
# ============================================================
ws0 = wb.active
ws0.title = "使用说明"
ws0.sheet_properties.tabColor = XL_PRIMARY_DARK
widths0 = {"A": 20, "B": 34, "C": 18, "D": 18, "E": 18, "F": 18}
for col, w in widths0.items():
    ws0.column_dimensions[col].width = w

ws0.merge_cells("A1:F1")
ws0["A1"] = "Harman 专业音频配单系统 · 第 0 期数据与规则模板"
ws0["A1"].font = TITLE_FONT
ws0["A1"].fill = PatternFill("solid", fgColor=XL_PRIMARY_DARK)
ws0["A1"].alignment = CENTER
ws0.row_dimensions[1].height = 34
ws0.merge_cells("A2:F2")
ws0["A2"] = "版本 v1.0 · 用途：在正式建站前，先把产品数据、场景、匹配规则梳理清楚（这是第 0 期的输入）"
ws0["A2"].font = SUB_FONT
ws0["A2"].fill = PatternFill("solid", fgColor=XL_PRIMARY)
ws0["A2"].alignment = LEFT
ws0.row_dimensions[2].height = 24


def section(ws, row, title):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    c = ws.cell(row=row, column=1)
    c.value = title
    c.font = Font(name="Microsoft YaHei", size=11, bold=True, color=XL_PRIMARY_DARK)
    c.fill = LIGHT_FILL
    c.alignment = LEFT
    ws.row_dimensions[row].height = 24


def para(ws, row, text, height=34):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    c = ws.cell(row=row, column=1)
    c.value = text
    c.font = BODY_FONT
    c.alignment = LEFT
    ws.row_dimensions[row].height = height


section(ws0, 4, "一、这份模板是做什么的")
para(ws0, 5, "网站要能自动帮你配单，前提是先把三样东西整理成结构化数据：有哪些产品、有哪些项目场景、以及产品之间如何匹配。本模板就是用来收集这三样东西的，填好后我们再据此建站。你不需要懂编程，按列填写即可。", 46)

section(ws0, 7, "二、四个工作表说明")
ws0["A8"] = "工作表"
ws0["B8"] = "用途与填写要点"
ws0.merge_cells("B8:F8")
style_header(ws0, 8, 6)
sheets_desc = [
    ("产品数据表", "记录 Harman 各品类产品及其技术参数。每个品类只填与自己相关的参数列，其他列留空即可。带 * 为必填。"),
    ("场景表", "定义项目场景及其需求参数（面积、目标声压级、安装方式等），用于第一步 selects 场景并过滤扬声器。"),
    ("匹配规则表", "用「条件 → 结果」描述配单规则，并区分硬约束（不满足就隐藏）与软提示（给出警告可保留）。需你逐条确认。"),
]
for i, (name, desc) in enumerate(sheets_desc):
    r = 9 + i
    ws0.cell(row=r, column=1, value=name).font = Font(name="Microsoft YaHei", size=10, bold=True, color=XL_PRIMARY_DARK)
    ws0.cell(row=r, column=1).alignment = LEFT
    ws0.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
    ws0.cell(row=r, column=2, value=desc).font = BODY_FONT
    ws0.cell(row=r, column=2).alignment = LEFT
    for c in range(1, 7):
        ws0.cell(row=r, column=c).border = BORDER
    ws0.row_dimensions[r].height = 40

section(ws0, 13, "三、填写约定")
para(ws0, 14, "1. 表头带 * 的为必填项；浅蓝色底的单元格是给你填写的区域。", 22)
para(ws0, 15, "2. 带下拉箭头的列（品牌、品类、状态等）请从下拉选项中选择，不要手动输入——这关系到系统能否正确识别。", 22)
para(ws0, 16, "3. 表内已放少量示例行供参照，备注列标注了「示例」。正式使用时可整行删除，不影响模板。", 22)
para(ws0, 17, "4. 一个产品的不适用参数留空即可，例如扬声器不用填功放功率列。", 22)

section(ws0, 19, "四、重要提醒")
para(ws0, 20, "· 示例产品的技术参数仅用于演示填写方式，正式数据请以 Harman 官方规格书 / 官网为准，避免误导客户。", 26)
para(ws0, 21, "· 匹配规则是系统的核心，必须由你作为应用工程师逐条确认口径（如功率余量系数取 1.5 还是 2.0）。" , 26)
para(ws0, 22, "· 品牌、品类、参数字段可以继续增加。先小批量录入跑通流程，再批量补充产品——完全没问题。", 26)


# ============================================================
# Sheet 2: 产品数据表
# ============================================================
ws1 = wb.create_sheet("产品数据表")
ws1.sheet_properties.tabColor = xl_color("#1D9E75")
prod_headers = [
    "序号", "产品ID*", "品牌*", "品类*", "型号*", "状态*", "适用场所标签",
    "扬声器类型", "额定功率AES(W)", "峰值功率(W)", "灵敏度(dB)", "标称阻抗(Ω)",
    "覆盖角(°)", "频响下限(Hz)", "频响上限(Hz)", "最大声压级(dB)", "防护等级",
    "输入通道数", "输出通道数", "网络协议", "功放输出功率(W)", "功放负载条件",
    "功放通道数", "支持定压", "资料链接", "备注",
]
for i, h in enumerate(prod_headers, 1):
    ws1.cell(row=1, column=i, value=h)
style_header(ws1, 1, len(prod_headers))

prod_comments = {
    2: "唯一编码，建议「品类缩写-品牌缩写-型号」，如 SPK-JBL-C28。程序用它识别产品，填后尽量不要改。",
    3: "从下拉选择。可选：JBL Professional / Crown / dbx / BSS Audio / Soundcraft / Lexicon / AKG / DigiTech / 其他。",
    4: "从下拉选择。扬声器 / 音频处理器 / 功放 / 调音台 / 麦克风 / 其他。决定该产品出现在配单的哪一步。",
    6: "在用 / 停产 / 待补充。停产产品建议保留数据但不参与新配单。",
    7: "可多选，用逗号分隔，如：会议室,报告厅,剧场。用于场景匹配扬声器。",
    8: "仅扬声器填写。线阵 / 点源全频 / 吸顶 / 壁挂 / 补声 / 低音炮 / 便携有源 / 其他。",
    9: "仅扬声器填写。AES 额定连续功率，单位瓦；有源扬声器可填其额定输出。",
    10: "仅扬声器填写。峰值功率，单位瓦。",
    11: "仅扬声器填写。1W/1m 灵敏度，单位 dB。",
    12: "仅扬声器填写。标称阻抗，单位欧姆，如 8、4、70V/100V 定压系统另见「支持定压」列。",
    13: "仅扬声器填写。水平覆盖角，单位度，如 90。",
    14: "仅扬声器填写。频响下限，单位 Hz。",
    15: "仅扬声器填写。频响上限，单位 Hz。",
    16: "仅扬声器填写。厂家标称最大声压级，单位 dB。",
    17: "仅扬声器填写。室内 / IPX4 / IPX5 / IPX6 / 其他。户外场景据此过滤。",
    18: "仅处理器填写。输入通道数。",
    19: "仅处理器填写。输出通道数。",
    20: "仅处理器填写。网络协议，如 Dante / AVB / 模拟。",
    21: "仅功放填写。每通道输出功率，单位瓦，需配合「功放负载条件」列理解。",
    22: "仅功放填写。功率对应的负载，如 8Ω / 4Ω / 2Ω。",
    23: "仅功放填写。通道数，如 2、4。",
    24: "仅扬声器/功放填写。是 / 否 / 不适用。定压系统（70V/100V）用。",
    25: "官方规格书或产品页链接，方便客户查看。",
}
for col, txt in prod_comments.items():
    add_comment(ws1.cell(row=1, column=col), txt)

sample_products = [
    [1, "SPK-JBL-C28", "JBL Professional", "扬声器", "Control 28-1", "在用", "会议室,报告厅,零售", "壁挂", 175, 700, 92, 8, 90, 45, 19000, 112, "室内", None, None, None, None, None, None, "否", "https://jblpro.com", "示例数据，请以官方规格书为准"],
    [2, "SPK-JBL-PRX812", "JBL Professional", "扬声器", "PRX812W", "在用", "报告厅,剧场,活动", "便携有源", 1500, 3000, None, 8, 90, 52, 20000, 134, "室内", None, None, None, None, None, None, "否", "https://jblpro.com", "示例数据，请以官方规格书为准"],
    [3, "SPK-JBL-CSS8008", "JBL Professional", "扬声器", "CSS8008", "在用", "会议室,走廊,背景音乐", "吸顶", 30, None, 96, None, None, 65, 17000, None, "室内", None, None, None, None, None, None, "是", "https://jblpro.com", "示例；额定功率为定压抽头值"],
    [4, "AMP-CRN-XLS1502", "Crown", "功放", "XLS1502", "在用", "全场景", None, None, None, None, None, None, None, None, None, None, None, None, None, 525, "8Ω", 2, "否", "https://crownaudio.com", "示例数据，请以官方规格书为准"],
    [5, "AMP-CRN-DCI450", "Crown", "功放", "DCI4-450N", "在用", "全场景", None, None, None, None, None, None, None, None, None, None, None, None, None, 450, "8Ω", 4, "否", "https://crownaudio.com", "示例；支持 Dante 网络"],
    [6, "DSP-BSS-BLU100", "BSS Audio", "音频处理器", "BLU-100", "在用", "全场景", None, None, None, None, None, None, None, None, None, None, 2, 4, "Dante/AVB", None, None, None, None, "https://bssaudio.com", "示例数据，请以官方规格书为准"],
]

input_cols = set(range(2, len(prod_headers) + 1))
for r, row in enumerate(sample_products, 2):
    for c, val in enumerate(row, 1):
        ws1.cell(row=r, column=c, value=val)
    apply_body_style(ws1, r, len(prod_headers), input_cols=input_cols, wrap_cols={7, 25, 26})

# 预留空白录入行
for r in range(8, 18):
    for c in range(1, len(prod_headers) + 1):
        cell = ws1.cell(row=r, column=c)
        cell.fill = INPUT_FILL
        cell.font = BODY_FONT
        cell.border = BORDER
        cell.alignment = CENTER
    ws1.cell(row=r, column=1, value=None)
    ws1.row_dimensions[r].height = 22

widths1 = [6, 18, 17, 13, 16, 9, 22, 12, 13, 13, 11, 12, 10, 12, 12, 13, 10, 10, 10, 14, 14, 13, 10, 9, 26, 26]
for i, w in enumerate(widths1, 1):
    ws1.column_dimensions[get_column_letter(i)].width = w
ws1.freeze_panes = "B2"
ws1.auto_filter.ref = f"A1:Z17"

dv_brand = DataValidation(type="list", formula1='"JBL Professional,Crown,dbx,BSS Audio,Soundcraft,Lexicon,AKG,DigiTech,其他"', allow_blank=True)
dv_cat = DataValidation(type="list", formula1='"扬声器,音频处理器,功放,调音台,麦克风,其他"', allow_blank=True)
dv_status = DataValidation(type="list", formula1='"在用,停产,待补充"', allow_blank=True)
dv_spk = DataValidation(type="list", formula1='"线阵,点源全频,吸顶,壁挂,补声,低音炮,便携有源,其他"', allow_blank=True)
dv_ip = DataValidation(type="list", formula1='"室内,IPX4,IPX5,IPX6,其他"', allow_blank=True)
dv_volt = DataValidation(type="list", formula1='"是,否,不适用"', allow_blank=True)
for dv, rng in [(dv_brand, "C2:C17"), (dv_cat, "D2:D17"), (dv_status, "F2:F17"),
                (dv_spk, "H2:H17"), (dv_ip, "Q2:Q17"), (dv_volt, "X2:X17")]:
    ws1.add_data_validation(dv)
    dv.add(rng)

ws1.conditional_formatting.add("F2:F17", FormulaRule(formula=['$F2="停产"'], fill=PatternFill("solid", fgColor=XL_GRAY_FILL), font=Font(color=XL_MUTED)))


# ============================================================
# Sheet 3: 场景表
# ============================================================
ws2 = wb.create_sheet("场景表")
ws2.sheet_properties.tabColor = xl_color("#BA7517")
scene_headers = ["序号", "场景ID*", "场景名称*", "场所类型*", "典型面积(㎡)", "层高(m)", "目标声压级(dB)", "主要用途", "安装方式偏好", "规模", "关键需求描述", "备注"]
for i, h in enumerate(scene_headers, 1):
    ws2.cell(row=1, column=i, value=h)
style_header(ws2, 1, len(scene_headers))

scene_comments = {
    2: "唯一编码，如 SCENE-001。程序用它识别场景。",
    3: "客户看得懂的名字，如「小型会议室」「多功能报告厅」。",
    4: "从下拉选择：室内 / 室外 / 半室外。户外场景会过滤出具备防护等级的产品。",
    5: "典型面积，单位平方米，用于估算规模与扬声器数量。",
    6: "层高，单位米，影响线阵/吸顶选择。",
    7: "目标声压级，单位 dB，是扬声器选型的关键约束。",
    8: "从下拉选择：语言扩声 / 音乐扩声 / 综合 / 背景音乐。",
    9: "从下拉选择：吸顶 / 壁挂 / 线阵 / 便携 / 落地 / 不限。",
    10: "从下拉选择：小型 / 中型 / 大型。",
    11: "用一句话描述该场景的特殊要求，便于人工复核。",
}
for col, txt in scene_comments.items():
    add_comment(ws2.cell(row=1, column=col), txt)

sample_scenes = [
    [1, "SCENE-001", "小型会议室", "室内", 40, 3, 85, "语言扩声", "吸顶", "小型", "语言清晰度高，需配话筒", "示例，可按公司实际场景改"],
    [2, "SCENE-002", "多功能报告厅", "室内", 200, 5, 95, "综合", "壁挂", "中型", "兼顾语言与媒体播放", "示例，可按公司实际场景改"],
    [3, "SCENE-003", "剧场 / 演出", "室内", 800, 10, 105, "音乐扩声", "线阵", "大型", "声压级与覆盖要求高", "示例，可按公司实际场景改"],
    [4, "SCENE-004", "体育馆", "室内", 2000, 15, 100, "综合", "线阵", "大型", "覆盖均匀，延时系统", "示例，可按公司实际场景改"],
    [5, "SCENE-005", "户外广场", "室外", 500, None, 100, "综合", "便携", "中型", "需防水、便携布撤", "示例，可按公司实际场景改"],
]
for r, row in enumerate(sample_scenes, 2):
    for c, val in enumerate(row, 1):
        ws2.cell(row=r, column=c, value=val)
    apply_body_style(ws2, r, len(scene_headers), input_cols=set(range(2, 13)), wrap_cols={11, 12})
for r in range(7, 12):
    for c in range(1, len(scene_headers) + 1):
        cell = ws2.cell(row=r, column=c)
        cell.fill = INPUT_FILL
        cell.font = BODY_FONT
        cell.border = BORDER
        cell.alignment = CENTER
    ws2.row_dimensions[r].height = 22

widths2 = [6, 14, 18, 11, 13, 9, 14, 12, 13, 9, 30, 24]
for i, w in enumerate(widths2, 1):
    ws2.column_dimensions[get_column_letter(i)].width = w
ws2.freeze_panes = "B2"
ws2.auto_filter.ref = "A1:L11"

dv_place = DataValidation(type="list", formula1='"室内,室外,半室外"', allow_blank=True)
dv_use = DataValidation(type="list", formula1='"语言扩声,音乐扩声,综合,背景音乐"', allow_blank=True)
dv_inst = DataValidation(type="list", formula1='"吸顶,壁挂,线阵,便携,落地,不限"', allow_blank=True)
dv_size = DataValidation(type="list", formula1='"小型,中型,大型"', allow_blank=True)
for dv, rng in [(dv_place, "D2:D11"), (dv_use, "H2:H11"), (dv_inst, "I2:I11"), (dv_size, "J2:J11")]:
    ws2.add_data_validation(dv)
    dv.add(rng)


# ============================================================
# Sheet 4: 匹配规则表
# ============================================================
ws3 = wb.create_sheet("匹配规则表")
ws3.sheet_properties.tabColor = xl_color("#A32D2D")
rule_headers = ["规则ID*", "规则名称*", "规则类型*", "作用环节*", "输入参数", "匹配条件", "参数值/公式", "目标品类", "目标筛选字段", "不满足时处理", "提示文案", "启用状态", "专家确认状态", "备注"]
for i, h in enumerate(rule_headers, 1):
    ws3.cell(row=1, column=i, value=h)
style_header(ws3, 1, len(rule_headers))

rule_comments = {
    1: "唯一编码，如 R-AMP-01。便于后期引用和修改。",
    2: "用一句话说清规则，如「功放功率不低于扬声器额定功率的 1.5 倍」。",
    3: "硬约束：不满足就隐藏该产品；软提示：保留产品但给出警告。请从下拉选择。",
    4: "这条规则在哪一步生效，如「扬声器→功放」。",
    5: "引用哪个字段，格式「产品品类.字段名」，如「扬声器.额定功率AES」。",
    6: "≥ / ≤ / = / 包含 / 兼容 / 不包含。从下拉选择。",
    7: "比较的基准值或公式，如「扬声器.额定功率AES × 1.5」。系数可在此修改。",
    8: "规则作用于哪个品类的候选产品。",
    9: "该品类里用于比较的字段，如「功放输出功率」。",
    10: "隐藏 / 警告提示。从下拉选择。",
    11: "给客户看的提示文字，如「该功放功率余量偏小，建议加大」。",
    12: "启用 / 停用。停用的规则不参与过滤，方便对比测试。",
    13: "待确认 / 已确认 / 需修改。请你逐条确认后更新此列。",
}
for col, txt in rule_comments.items():
    add_comment(ws3.cell(row=1, column=col), txt)

sample_rules = [
    ["R-SPK-01", "扬声器最大声压级满足场景需求", "硬约束", "场景→扬声器", "场景.目标声压级", "≤", "扬声器.最大声压级", "扬声器", "最大声压级(dB)", "隐藏", "该扬声器声压级达不到场景要求", "启用", "待确认", "示例规则，请确认阈值口径"],
    ["R-SPK-02", "户外场景需具备防护等级", "硬约束", "场景→扬声器", "场景.场所类型=室外", "≥", "IPX4", "扬声器", "防护等级", "隐藏", "户外场景请选用具备防护等级的型号", "启用", "待确认", "示例规则，IP 等级请确认"],
    ["R-SPK-03", "扬声器类型匹配安装方式", "软提示", "场景→扬声器", "场景.安装方式偏好", "=", "扬声器.扬声器类型", "扬声器", "扬声器类型", "警告提示", "该扬声器类型与场景推荐安装方式不同", "启用", "待确认", "软提示：保留产品，仅提醒"],
    ["R-DSP-01", "处理器输出通道满足扬声器分区", "硬约束", "扬声器→处理器", "扬声器.分区数量", "≤", "处理器.输出通道数", "音频处理器", "输出通道数", "隐藏", "处理器输出通道不足", "启用", "待确认", "分区数量来源需明确"],
    ["R-DSP-02", "处理器网络协议兼容", "软提示", "扬声器→处理器", "扬声器.网络协议", "兼容", "处理器.网络协议", "音频处理器", "网络协议", "警告提示", "网络协议不一致，可能需增加转换器", "启用", "待确认", "示例规则"],
    ["R-AMP-01", "功放功率不低于额定功率1.5倍", "硬约束", "扬声器→功放", "功放输出功率", "≥", "扬声器.额定功率AES × 1.5", "功放", "功放输出功率(W)", "隐藏", "功放功率不足，不建议驱动该扬声器", "启用", "待确认", "余量系数 1.5 请专家确认"],
    ["R-AMP-02", "功放功率不超过额定功率3倍", "软提示", "扬声器→功放", "功放输出功率", "≤", "扬声器.额定功率AES × 3", "功放", "功放输出功率(W)", "警告提示", "功放功率余量偏大，注意保护扬声器", "启用", "待确认", "上限系数 3 请专家确认"],
    ["R-AMP-03", "功放支持扬声器标称阻抗", "硬约束", "扬声器→功放", "功放负载条件", "兼容", "扬声器.标称阻抗", "功放", "功放负载条件", "隐藏", "功放不支持该阻抗负载", "启用", "待确认", "示例规则"],
    ["R-AMP-04", "功放通道数满足扬声器数量", "硬约束", "扬声器→功放", "扬声器.数量", "≤", "功放.功放通道数", "功放", "功放通道数", "隐藏", "功放通道数不足", "启用", "待确认", "数量来源需明确"],
    ["R-AMP-05", "定压系统匹配定压扬声器", "硬约束", "扬声器→功放", "扬声器.支持定压", "=", "是", "扬声器", "支持定压", "隐藏", "定压系统需选用支持定压的扬声器", "停用", "待确认", "示例；默认停用，按需启用"],
]
for r, row in enumerate(sample_rules, 2):
    for c, val in enumerate(row, 1):
        ws3.cell(row=r, column=c, value=val)
    apply_body_style(ws3, r, len(rule_headers), input_cols=set(range(1, 15)), wrap_cols={2, 5, 7, 11, 14})
for r in range(12, 22):
    for c in range(1, len(rule_headers) + 1):
        cell = ws3.cell(row=r, column=c)
        cell.fill = INPUT_FILL
        cell.font = BODY_FONT
        cell.border = BORDER
        cell.alignment = CENTER
    ws3.row_dimensions[r].height = 22

widths3 = [13, 26, 11, 17, 22, 10, 25, 13, 17, 13, 30, 10, 13, 26]
for i, w in enumerate(widths3, 1):
    ws3.column_dimensions[get_column_letter(i)].width = w
ws3.freeze_panes = "C2"
ws3.auto_filter.ref = "A1:N21"

dv_type = DataValidation(type="list", formula1='"硬约束,软提示"', allow_blank=True)
dv_stage = DataValidation(type="list", formula1='"场景→扬声器,扬声器→处理器,扬声器→功放,处理器→功放,场景→功放,其他"', allow_blank=True)
dv_cond = DataValidation(type="list", formula1='"≥,≤,=,包含,兼容,不包含"', allow_blank=True)
dv_handle = DataValidation(type="list", formula1='"隐藏,警告提示"', allow_blank=True)
dv_on = DataValidation(type="list", formula1='"启用,停用"', allow_blank=True)
dv_confirm = DataValidation(type="list", formula1='"待确认,已确认,需修改"', allow_blank=True)
for dv, rng in [(dv_type, "C2:C21"), (dv_stage, "D2:D21"), (dv_cond, "F2:F21"),
                (dv_handle, "J2:J21"), (dv_on, "L2:L21"), (dv_confirm, "M2:M21")]:
    ws3.add_data_validation(dv)
    dv.add(rng)

ws3.conditional_formatting.add("C2:C21", FormulaRule(formula=['$C2="硬约束"'], fill=PatternFill("solid", fgColor=XL_RED_FILL), font=Font(color=XL_RED_TEXT)))
ws3.conditional_formatting.add("C2:C21", FormulaRule(formula=['$C2="软提示"'], fill=PatternFill("solid", fgColor=XL_YELLOW_FILL), font=Font(color=XL_YELLOW_TEXT)))
ws3.conditional_formatting.add("M2:M21", FormulaRule(formula=['$M2="待确认"'], fill=PatternFill("solid", fgColor=XL_YELLOW_FILL), font=Font(color=XL_YELLOW_TEXT)))
ws3.conditional_formatting.add("M2:M21", FormulaRule(formula=['$M2="已确认"'], fill=PatternFill("solid", fgColor=XL_GREEN_FILL), font=Font(color=XL_GREEN_TEXT)))
ws3.conditional_formatting.add("M2:M21", FormulaRule(formula=['$M2="需修改"'], fill=PatternFill("solid", fgColor=XL_RED_FILL), font=Font(color=XL_RED_TEXT)))

wb.save("/Users/gongjie/Documents/WorkBuddyProject/test/Harman配单_第0期数据与规则模板.xlsx")
print("saved")
