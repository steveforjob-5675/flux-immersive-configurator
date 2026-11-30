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
XL_CALC = xl_color("#FFF2CC")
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
XL_ORANGE_FILL = xl_color("#FCE4D6")

thin = Side(style="thin", color=XL_BORDER)
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

HEAD_FILL = PatternFill("solid", fgColor=XL_PRIMARY)
HEAD_FONT = Font(name="Microsoft YaHei", size=10, bold=True, color=XL_HEADER_TEXT)
TITLE_FONT = Font(name="Microsoft YaHei", size=14, bold=True, color=XL_HEADER_TEXT)
SUB_FONT = Font(name="Microsoft YaHei", size=10, color=XL_HEADER_TEXT)
BODY_FONT = Font(name="Microsoft YaHei", size=10, color=XL_TEXT)
BOLD_FONT = Font(name="Microsoft YaHei", size=10, bold=True, color=XL_PRIMARY_DARK)
NOTE_FONT = Font(name="Microsoft YaHei", size=10, color=XL_MUTED)
INPUT_FILL = PatternFill("solid", fgColor=XL_INPUT)
CALC_FILL = PatternFill("solid", fgColor=XL_CALC)
LIGHT_FILL = PatternFill("solid", fgColor=XL_LIGHT)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)

wb = Workbook()
wb.properties.title = "FLUX沉浸声_第0期数据与规则模板_V5"


def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEAD_FILL
        cell.font = HEAD_FONT
        cell.alignment = CENTER
        cell.border = BORDER
    ws.row_dimensions[row].height = 32


def add_comment(cell, text):
    cm = Comment(text, "配单系统")
    cm.width = 280
    cm.height = 120
    cell.comment = cm


def apply_body_style(ws, r, ncols, input_cols=None, wrap_cols=None, height=32):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=r, column=c)
        cell.font = BODY_FONT
        cell.border = BORDER
        cell.alignment = CENTER
        if input_cols and c in input_cols:
            cell.fill = INPUT_FILL
        if wrap_cols and c in wrap_cols:
            cell.alignment = LEFT
    ws.row_dimensions[r].height = height


def section(ws, row, title, ncols=6):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1)
    c.value = title
    c.font = Font(name="Microsoft YaHei", size=11, bold=True, color=XL_PRIMARY_DARK)
    c.fill = LIGHT_FILL
    c.alignment = LEFT
    ws.row_dimensions[row].height = 24


def para(ws, row, text, ncols=6, height=30):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1)
    c.value = text
    c.font = BODY_FONT
    c.alignment = LEFT
    ws.row_dimensions[row].height = height


# ============================================================
# Sheet 1: 审核说明
# ============================================================
ws0 = wb.active
ws0.title = "审核说明"
ws0.sheet_properties.tabColor = XL_PRIMARY_DARK
for col, w in {"A": 40, "B": 16, "C": 22, "D": 16, "E": 30, "F": 16}.items():
    ws0.column_dimensions[col].width = w

ws0.merge_cells("A1:F1")
ws0["A1"] = "FLUX 沉浸声系统 · 配单数据与规则模板 V5（待校对）"
ws0["A1"].font = TITLE_FONT
ws0["A1"].fill = PatternFill("solid", fgColor=XL_PRIMARY_DARK)
ws0["A1"].alignment = CENTER
ws0.row_dimensions[1].height = 36
ws0.merge_cells("A2:F2")
ws0["A2"] = "已按您本次要求更新：信号路由与沉浸声引擎的产品栏拆分为「产品 / 描述」两栏"
ws0["A2"].font = SUB_FONT
ws0["A2"].fill = PatternFill("solid", fgColor=XL_PRIMARY)
ws0["A2"].alignment = LEFT
ws0.row_dimensions[2].height = 24

section(ws0, 4, "一、V5 相比 V4 改了什么")
changes = [
    "① 信号路由：「组件」栏拆分为「产品」「描述」两栏，例如 产品=BSS BLU-806DA、描述=网络数字音频处理器。",
    "② 沉浸声引擎：「包含设备 / 软件组件」栏同样拆分为「产品」「描述」两栏，例如 产品=SuperFLUX Dimension9、描述=沉浸声核心主机。",
    "③ 网页「产品说明」列将直接读取本模板的「描述」栏，二者一一对应。",
    "④ 网页沉浸声引擎的产品数量改为固定不可修改（其余数量仍可手动改）。",
    "⑤ V4 的其他内容（场景、全频、超低、功放参数与自动判断、规则等）均保留不变。",
]
for i, s in enumerate(changes):
    r = 5 + i
    ws0.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws0.cell(row=r, column=1)
    c.value = s
    c.font = BODY_FONT
    c.alignment = LEFT
    c.fill = LIGHT_FILL
    for cc in range(1, 7):
        ws0.cell(row=r, column=cc).border = BORDER
    ws0.row_dimensions[r].height = 24

section(ws0, 11, "二、请优先校对这一处")
para(ws0, 12, "★ 唯一待校对项：您要求新增扬声器功率与最大声压级，但未给具体数值。表中填的是参考值（批注已注明），请按官方规格书校对后修改——这些数值会进入功放计算。", 6)
para(ws0, 13, "其余各项（功放自动判断、单通道优先、2Ω 禁止桥接、路由与引擎产品/描述拆分等）均已按您的确认更新，如无异议即可定稿。", 6)

section(ws0, 15, "三、工作表导航")
nav = [
    ("待确认清单", "★ 先看：1 项待校对 + 9 项已确认"),
    ("应用场景", "2 种基础场景"),
    ("主扩全频扬声器", "场景 → 型号 → 最小数量 → 功率/声压级"),
    ("超低绑定", "全频 → 超低强制绑定 + 推荐数量"),
    ("功放选型", "两款功放的功率参数（可改）"),
    ("功放计算", "★ 核心：单通道/桥接自动判断 + 台数计算"),
    ("信号路由", "方案一、方案二的产品 / 描述与数量约束"),
    ("沉浸声引擎", "三套引擎套装的产品 / 描述（数量固定）"),
    ("匹配规则表", "全部判断逻辑的审核清单"),
]
for i, (name, desc) in enumerate(nav):
    r = 16 + i
    ws0.cell(row=r, column=1, value=name).font = BOLD_FONT
    ws0.cell(row=r, column=1).alignment = LEFT
    ws0.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
    ws0.cell(row=r, column=2, value=desc).font = BODY_FONT
    ws0.cell(row=r, column=2).alignment = LEFT
    for c in range(1, 7):
        ws0.cell(row=r, column=c).border = BORDER
    ws0.row_dimensions[r].height = 22

section(ws0, 26, "四、颜色约定")
para(ws0, 27, "浅蓝底 = 可改输入；浅黄底 = 公式自动计算（勿手填）；橙色 = 硬约束；绿色 = 已确认/满足。", 6)


# ============================================================
# Sheet 2: 待确认清单
# ============================================================
wsq = wb.create_sheet("待确认清单")
wsq.sheet_properties.tabColor = xl_color("#C00000")
q_headers = ["编号", "环节", "问题 / 说明", "影响", "处理方式", "状态"]
for i, h in enumerate(q_headers, 1):
    wsq.cell(row=1, column=i, value=h)
style_header(wsq, 1, len(q_headers))

q_rows = [
    [1, "②③ 扬声器", "您要求新增功率与最大声压级，但未给具体数值。表中为参考值。", "数值进入功放计算，影响选型", "请按官方规格书校对「主扩全频扬声器」「超低绑定」中的功率/声压级/阻抗", "待确认"],
    [2, "④ 功放", "功率余量系数默认 1.5（可改）。", "决定所需每通道功率", "已放在「功放计算」B8，按需修改", "已确认"],
    [3, "④ 功放", "有源/无源按我的推断：VRX32-LA、VRX918S 无源；其余有源。", "决定走功放还是信号路由", "已按建议写入各表", "已确认"],
    [4, "② 型号", "型号拼写统一为 JBL EON712（原写 ENON712）。", "产品库唯一编号", "已按建议统一", "已确认"],
    [5, "③ 超低", "未绑定的超低型号行已按您的要求删除。", "超低绑定关系", "已从「超低绑定」表移除该行", "已确认"],
    [6, "③ 超低", "PRX918XLF 推荐数量按场景区分：镜框式 4 只 / 开放式 6 只；数量仍可随意填写。", "影响扬声器总数", "已写入「超低绑定」表对应两行", "已确认"],
    [7, "⑤ 路由", "输出卡数量口径按「全频+超低合计通道数」计算。", "影响输出卡与 BOB2", "已按建议写入规则表 R12", "已确认"],
    [8, "⑤ 方案二", "调音台 16 通道限制的总数按「含超低」计。", "决定方案二是否可选", "已按建议写入规则表 R14", "已确认"],
    [9, "④ 功放", "两款功放之间不再人工二选一，改由「功放计算」自动判断。", "决定无源场景选型", "已实现为公式，见「功放计算」", "已确认"],
    [10, "④ 功放", "单通道/桥接自动判断：两者都满足时优先单通道；2Ω 阻抗禁止桥接。", "决定功放模式与所需台数", "已按您的确认写入「功放计算」表与规则 R17/R18", "已确认"],
]
for r, row in enumerate(q_rows, 2):
    for c, val in enumerate(row, 1):
        wsq.cell(row=r, column=c, value=val)
    apply_body_style(wsq, r, len(q_headers), input_cols={6}, wrap_cols={3, 4, 5}, height=54)

for i, w in enumerate([7, 16, 54, 26, 42, 11], 1):
    wsq.column_dimensions[get_column_letter(i)].width = w
wsq.freeze_panes = "C2"
wsq.auto_filter.ref = "A1:F11"
dv_status = DataValidation(type="list", formula1='"待确认,已确认,需修改"', allow_blank=True)
wsq.add_data_validation(dv_status)
dv_status.add("F2:F11")
wsq.conditional_formatting.add("F2:F11", FormulaRule(formula=['$F2="待确认"'], fill=PatternFill("solid", fgColor=XL_YELLOW_FILL), font=Font(color=XL_YELLOW_TEXT)))
wsq.conditional_formatting.add("F2:F11", FormulaRule(formula=['$F2="已确认"'], fill=PatternFill("solid", fgColor=XL_GREEN_FILL), font=Font(color=XL_GREEN_TEXT)))
wsq.conditional_formatting.add("F2:F11", FormulaRule(formula=['$F2="需修改"'], fill=PatternFill("solid", fgColor=XL_RED_FILL), font=Font(color=XL_RED_TEXT)))


# ============================================================
# Sheet 3: 应用场景
# ============================================================
ws1 = wb.create_sheet("应用场景")
ws1.sheet_properties.tabColor = xl_color("#1D9E75")
h1 = ["序号", "场景ID", "场景名称", "备注"]
for i, h in enumerate(h1, 1):
    ws1.cell(row=1, column=i, value=h)
style_header(ws1, 1, len(h1))
for r, row in enumerate([[1, "SCENE-PROSCENIUM", "镜框式舞台", ""], [2, "SCENE-OPEN", "开放式舞台", ""]], 2):
    for c, val in enumerate(row, 1):
        ws1.cell(row=r, column=c, value=val)
    apply_body_style(ws1, r, len(h1), input_cols={2, 3, 4}, wrap_cols={4})
for i, w in enumerate([7, 24, 20, 40], 1):
    ws1.column_dimensions[get_column_letter(i)].width = w
ws1.freeze_panes = "A2"
ws1.auto_filter.ref = "A1:D3"


# ============================================================
# Sheet 4: 主扩全频扬声器
# ============================================================
ws2 = wb.create_sheet("主扩全频扬声器")
ws2.sheet_properties.tabColor = xl_color("#1D9E75")
h2 = ["序号", "应用场景", "可选全频型号", "最小建议数量", "驱动类型", "额定功率(W)", "最大声压级(dB)", "阻抗(Ω)", "备注"]
for i, h in enumerate(h2, 1):
    ws2.cell(row=1, column=i, value=h)
style_header(ws2, 1, len(h2))
add_comment(ws2.cell(row=1, column=6), "有源扬声器填内置功放功率；无源填 AES 额定功率。当前为参考值，请按官方规格书校对。")
add_comment(ws2.cell(row=1, column=7), "厂家标称最大声压级。当前为参考值，请按官方规格书校对。")
add_comment(ws2.cell(row=1, column=8), "无源扬声器填标称阻抗（如 8）；有源填「不适用」。")
spk_rows = [
    [1, "镜框式舞台", "JBL VRX32-LA", "15 只起", "无源", 1200, 133, 8, "参考值待核实"],
    [2, "镜框式舞台", "JBL PRX935", "5 只起", "有源", 2000, 139, "不适用", "参考值待核实"],
    [3, "开放式舞台", "JBL PRX-912", "18 只起", "有源", 1500, 136, "不适用", "参考值待核实"],
    [4, "开放式舞台", "JBL EON712", "9 只起", "有源", 1300, 127, "不适用", "型号已统一为 EON712；参数待核实"],
]
for r, row in enumerate(spk_rows, 2):
    for c, val in enumerate(row, 1):
        ws2.cell(row=r, column=c, value=val)
    apply_body_style(ws2, r, len(h2), input_cols={2, 3, 4, 5, 6, 7, 8, 9}, wrap_cols={9}, height=30)
for i, w in enumerate([7, 16, 20, 14, 11, 14, 16, 11, 30], 1):
    ws2.column_dimensions[get_column_letter(i)].width = w
ws2.freeze_panes = "C2"
ws2.auto_filter.ref = "A1:I5"
dv_scene = DataValidation(type="list", formula1='"镜框式舞台,开放式舞台"', allow_blank=True)
dv_drive = DataValidation(type="list", formula1='"有源,无源"', allow_blank=True)
ws2.add_data_validation(dv_scene)
ws2.add_data_validation(dv_drive)
dv_scene.add("B2:B5")
dv_drive.add("E2:E5")


# ============================================================
# Sheet 5: 超低绑定
# ============================================================
ws3 = wb.create_sheet("超低绑定")
ws3.sheet_properties.tabColor = xl_color("#1D9E75")
h3 = ["序号", "已选全频扬声器", "匹配的超低频型号", "绑定方式", "驱动类型", "额定功率(W)", "最大声压级(dB)", "阻抗(Ω)", "推荐数量", "数量规则", "备注"]
for i, h in enumerate(h3, 1):
    ws3.cell(row=1, column=i, value=h)
style_header(ws3, 1, len(h3))
add_comment(ws3.cell(row=1, column=9), "您提供的推荐数量；客户可自行填写任意数量。")
sub_rows = [
    [1, "JBL VRX32-LA", "JBL VRX918S", "强制绑定", "无源", 800, 131, 8, "5 只", "可随意填写", "镜框式舞台；参考值待核实"],
    [2, "JBL PRX935", "JBL PRX918XLF", "强制绑定", "有源", 2000, 139, "不适用", "4 只", "可随意填写", "镜框式场景推荐 4 只；参数参考值待核实"],
    [3, "JBL PRX-912", "JBL PRX918XLF", "强制绑定", "有源", 2000, 139, "不适用", "6 只", "可随意填写", "开放式场景推荐 6 只；参数参考值待核实"],
    [4, "JBL EON712", "JBL EON718S", "强制绑定", "有源", 1500, 131, "不适用", "2 只", "可随意填写", "参考值待核实"],
]
for r, row in enumerate(sub_rows, 2):
    for c, val in enumerate(row, 1):
        ws3.cell(row=r, column=c, value=val)
    apply_body_style(ws3, r, len(h3), input_cols={2, 3, 5, 6, 7, 8, 9, 10, 11}, wrap_cols={11}, height=32)
for i, w in enumerate([7, 20, 22, 12, 11, 14, 16, 11, 11, 14, 44], 1):
    ws3.column_dimensions[get_column_letter(i)].width = w
ws3.freeze_panes = "C2"
ws3.auto_filter.ref = "A1:K5"


# ============================================================
# Sheet 6: 功放选型
# ============================================================
ws4 = wb.create_sheet("功放选型")
ws4.sheet_properties.tabColor = xl_color("#185FA5")
h4 = ["序号", "功放型号", "通道数", "16Ω(W/路)", "8Ω(W/路)", "4Ω(W/路)", "2Ω(W/路)", "16Ω桥接(W)", "8Ω桥接(W)", "4Ω桥接(W)", "备注"]
for i, h in enumerate(h4, 1):
    ws4.cell(row=1, column=i, value=h)
style_header(ws4, 1, len(h4))
add_comment(ws4.cell(row=1, column=3), "功放每台的物理通道数，用于计算所需台数。")
amp_rows = [
    [1, "JBL DSI LA4-D", 4, None, 1300, 2200, 1200, None, 4000, 2300, "16Ω 参数未提供"],
    [2, "Crown DCi 4|1250DA", 4, 625, 1250, 1250, 1250, 2500, 2500, 2500, ""],
]
for r, row in enumerate(amp_rows, 2):
    for c, val in enumerate(row, 1):
        ws4.cell(row=r, column=c, value=val)
    apply_body_style(ws4, r, len(h4), input_cols=set(range(2, 12)), wrap_cols={11}, height=30)
for i, w in enumerate([7, 24, 10, 13, 13, 13, 13, 15, 15, 15, 22], 1):
    ws4.column_dimensions[get_column_letter(i)].width = w
ws4.freeze_panes = "C2"
ws4.auto_filter.ref = "A1:K3"


# ============================================================
# Sheet 7: 功放计算（输入-双模式试算-自动结论）
# ============================================================
ws5 = wb.create_sheet("功放计算")
ws5.sheet_properties.tabColor = xl_color("#BF8F00")
for col, w in {"A": 26, "B": 17, "C": 15, "D": 15, "E": 17, "F": 15, "G": 15, "H": 36}.items():
    ws5.column_dimensions[col].width = w

ws5.merge_cells("A1:H1")
ws5["A1"] = "功放选型计算器 · 单通道 / 桥接自动判断"
ws5["A1"].font = TITLE_FONT
ws5["A1"].fill = PatternFill("solid", fgColor=XL_PRIMARY_DARK)
ws5["A1"].alignment = CENTER
ws5.row_dimensions[1].height = 34
ws5.merge_cells("A2:H2")
ws5["A2"] = "浅蓝=可改输入；浅黄=公式自动。系统同时试算单通道与桥接，两者都满足时优先单通道；2Ω 禁止桥接。"
ws5["A2"].font = SUB_FONT
ws5["A2"].fill = PatternFill("solid", fgColor=XL_PRIMARY)
ws5["A2"].alignment = LEFT
ws5.row_dimensions[2].height = 22

section(ws5, 4, "一、输入假设（可修改）", 8)
inputs = [
    (5, "最大单只扬声器额定功率(W)", 1200, "取无源扬声器中功率最大者；示例为 VRX32-LA 参考值"),
    (6, "无源扬声器总数量", 20, "示例为 VRX32-LA 15只 + VRX918S 5只"),
    (7, "扬声器阻抗", "8Ω", "从下拉选择，与扬声器标称阻抗一致"),
    (8, "功率余量系数", 1.5, "所需每路功率 = 额定功率 × 此系数"),
]
for row, label, val, tip in inputs:
    ws5.cell(row=row, column=1, value=label).font = BODY_FONT
    ws5.cell(row=row, column=1).alignment = LEFT
    ws5.cell(row=row, column=1).border = BORDER
    ws5.cell(row=row, column=2, value=val)
    ws5.cell(row=row, column=2).fill = INPUT_FILL
    ws5.cell(row=row, column=2).font = BODY_FONT
    ws5.cell(row=row, column=2).alignment = CENTER
    ws5.cell(row=row, column=2).border = BORDER
    ws5.merge_cells(start_row=row, start_column=3, end_row=row, end_column=8)
    ws5.cell(row=row, column=3, value=tip).font = NOTE_FONT
    ws5.cell(row=row, column=3).alignment = LEFT
    for c in range(3, 9):
        ws5.cell(row=row, column=c).border = BORDER
    ws5.row_dimensions[row].height = 24

section(ws5, 10, "二、计算区（公式自动，勿手填）", 8)
calc_rows = [
    (11, "所需每路输出功率(W)", '=IF(OR($B$5="",$B$8=""),"",$B$5*$B$8)'),
    (12, "所需输出路数", '=IF($B$6="","",$B$6)'),
    (13, "是否允许桥接", '=IF($B$7="2Ω","否","是")'),
]
for row, label, formula in calc_rows:
    ws5.cell(row=row, column=1, value=label).font = BODY_FONT
    ws5.cell(row=row, column=1).alignment = LEFT
    ws5.cell(row=row, column=1).border = BORDER
    ws5.cell(row=row, column=2, value=formula)
    ws5.cell(row=row, column=2).fill = CALC_FILL
    ws5.cell(row=row, column=2).font = BOLD_FONT
    ws5.cell(row=row, column=2).alignment = CENTER
    ws5.cell(row=row, column=2).border = BORDER
    ws5.merge_cells(start_row=row, start_column=3, end_row=row, end_column=8)
    for c in range(3, 9):
        ws5.cell(row=row, column=c).border = BORDER
    ws5.row_dimensions[row].height = 24

section(ws5, 15, "三、双模式试算（公式自动，判断过程透明可查）", 8)
try_headers = ["功放型号", "单通道每路(W)", "单通道满足?", "单通道台数", "桥接每路(W)", "桥接满足?", "桥接台数", "备注"]
for i, h in enumerate(try_headers, 1):
    ws5.cell(row=16, column=i, value=h)
style_header(ws5, 16, len(try_headers))
add_comment(ws5.cell(row=16, column=5), "桥接时两个通道合成一路，功率更高但台数翻倍；2Ω 阻抗无桥接档，判为禁止。")

amp_ref = [
    (17, 2, "'功放选型'!D2", "'功放选型'!E2", "'功放选型'!F2", "'功放选型'!G2", "'功放选型'!H2", "'功放选型'!I2", "'功放选型'!J2", "'功放选型'!C2"),
    (18, 3, "'功放选型'!D3", "'功放选型'!E3", "'功放选型'!F3", "'功放选型'!G3", "'功放选型'!H3", "'功放选型'!I3", "'功放选型'!J3", "'功放选型'!C3"),
]
for row, src, p16, p8, p4, p2, b16, b8, b4, ch in amp_ref:
    ws5.cell(row=row, column=1, value=f"='功放选型'!B{src}")
    ws5.cell(row=row, column=2, value=(
        f'=IF($B$7="8Ω",{p8},IF($B$7="4Ω",{p4},IF($B$7="2Ω",{p2},IF($B$7="16Ω",{p16},0))))'
    ))
    ws5.cell(row=row, column=3, value=f'=IF(OR(B{row}="",B{row}=0),"",IF(B{row}>=$B$11,"满足","不足"))')
    ws5.cell(row=row, column=4, value=f'=IF(OR({ch}="",{ch}=0),"",ROUNDUP($B$12/{ch},0))')
    ws5.cell(row=row, column=5, value=(
        f'=IF($B$7="2Ω",0,IF($B$7="8Ω",{b8},IF($B$7="4Ω",{b4},IF($B$7="16Ω",{b16},0))))'
    ))
    ws5.cell(row=row, column=6, value=(
        f'=IF($B$7="2Ω","禁止",IF(OR(E{row}="",E{row}=0),"",IF(E{row}>=$B$11,"满足","不足")))'
    ))
    ws5.cell(row=row, column=7, value=f'=ROUNDUP($B$12/2,0)')
    ws5.cell(row=row, column=8, value="功率不足/禁止的模式不选；台数按所需路数÷每台路数向上取整")
    for c in range(1, 9):
        cell = ws5.cell(row=row, column=c)
        cell.font = BODY_FONT
        cell.border = BORDER
        cell.alignment = LEFT if c in (1, 8) else CENTER
        if c in (2, 3, 4, 5, 6, 7):
            cell.fill = CALC_FILL
    ws5.row_dimensions[row].height = 32

section(ws5, 20, "四、自动结论（两者都满足时优先单通道）", 8)
final_headers = ["功放型号", "自动模式", "每路功率(W)", "每台路数", "所需台数", "结论", "判断依据", ""]
for i, h in enumerate(final_headers, 1):
    ws5.cell(row=21, column=i, value=h)
style_header(ws5, 21, 7)

for row, src in [(22, 17), (23, 18)]:
    ws5.cell(row=row, column=1, value=f"=A{src}")
    ws5.cell(row=row, column=2, value=f'=IF(C{src}="满足","单通道",IF(F{src}="满足","桥接","不可用"))')
    ws5.cell(row=row, column=3, value=f'=IF(B{row}="单通道",B{src},IF(B{row}="桥接",E{src},""))')
    ws5.cell(row=row, column=4, value=f'=IF(B{row}="单通道",\'功放选型\'!C{src-15},IF(B{row}="桥接",2,""))')
    ws5.cell(row=row, column=5, value=f'=IF(B{row}="单通道",D{src},IF(B{row}="桥接",G{src},""))')
    ws5.cell(row=row, column=6, value=f'=IF(B{row}="不可用","不可选","可选")')
    ws5.cell(row=row, column=7, value=(
        f'=IF(B{row}="单通道","单通道功率已够，优先选（台数少、成本低）",'
        f'IF(B{row}="桥接","单通道不够、桥接满足（台数翻倍）",'
        f'IF($B$7="2Ω","2Ω 禁止桥接，且单通道功率不足","单/桥接均不满足，不推荐")))'
    ))
    for c in range(1, 8):
        cell = ws5.cell(row=row, column=c)
        cell.font = BODY_FONT
        cell.border = BORDER
        cell.alignment = LEFT if c in (1, 7) else CENTER
        if c in (2, 3, 4, 5, 6):
            cell.fill = CALC_FILL
    ws5.row_dimensions[row].height = 34

para(ws5, 25, "说明：本表按「单只最大功率决定每路功率、总数量决定路数」计算。单通道与桥接同时试算，两者都满足时优先单通道（省台数）；2Ω 阻抗桥接会使每通道看到 1Ω，故禁止桥接。若系统含多种无源型号且功率差异大，请分组计算或按最大功率统一估算。", 8, 46)

dv_imp = DataValidation(type="list", formula1='"16Ω,8Ω,4Ω,2Ω"', allow_blank=True)
ws5.add_data_validation(dv_imp)
dv_imp.add("B7")
ws5.conditional_formatting.add("C17:C18", FormulaRule(formula=['$C17="满足"'], fill=PatternFill("solid", fgColor=XL_GREEN_FILL), font=Font(color=XL_GREEN_TEXT)))
ws5.conditional_formatting.add("C17:C18", FormulaRule(formula=['$C17="不足"'], fill=PatternFill("solid", fgColor=XL_RED_FILL), font=Font(color=XL_RED_TEXT)))
ws5.conditional_formatting.add("F17:F18", FormulaRule(formula=['$F17="满足"'], fill=PatternFill("solid", fgColor=XL_GREEN_FILL), font=Font(color=XL_GREEN_TEXT)))
ws5.conditional_formatting.add("F17:F18", FormulaRule(formula=['$F17="不足"'], fill=PatternFill("solid", fgColor=XL_RED_FILL), font=Font(color=XL_RED_TEXT)))
ws5.conditional_formatting.add("F17:F18", FormulaRule(formula=['$F17="禁止"'], fill=PatternFill("solid", fgColor=XL_YELLOW_FILL), font=Font(color=XL_YELLOW_TEXT)))
ws5.conditional_formatting.add("F22:F23", FormulaRule(formula=['$F22="可选"'], fill=PatternFill("solid", fgColor=XL_GREEN_FILL), font=Font(color=XL_GREEN_TEXT)))
ws5.conditional_formatting.add("F22:F23", FormulaRule(formula=['$F22="不可选"'], fill=PatternFill("solid", fgColor=XL_RED_FILL), font=Font(color=XL_RED_TEXT)))


# ============================================================
# Sheet 8: 信号路由
# ============================================================
ws6 = wb.create_sheet("信号路由")
ws6.sheet_properties.tabColor = xl_color("#185FA5")
h6 = ["序号", "方案", "产品", "描述", "数量规则", "约束条件", "备注"]
for i, h in enumerate(h6, 1):
    ws6.cell(row=1, column=i, value=h)
style_header(ws6, 1, len(h6))
para(ws6, 2, "触发条件：仅当系统配置包含「有源扬声器」时进入本步骤（已按建议确认）；二选一方案。「产品」= 品牌+型号，「描述」= 该产品说明，网页「产品说明」列直接读取本栏。", len(h6), 24)
ws6.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(h6))
for c in range(1, len(h6) + 1):
    ws6.cell(row=2, column=c).border = BORDER
route_rows = [
    [1, "方案一：音频处理器套装", "BSS BLU-806DA", "网络数字音频处理器", "1 台", "核心设备", ""],
    [2, "方案一：音频处理器套装", "Analog Input Card", "数字音频输入卡", "1 张（必配）", "必配组件", ""],
    [3, "方案一：音频处理器套装", "Analog Output Card", "数字音频输出卡", "由扬声器数量决定，每张 4 通道接 4 只", "输出卡 + 输入卡 ≤ 4 张；输入卡固定 1 张 → 输出卡最多 3 张（12 通道）", "数量按全频+超低合计（已确认）"],
    [4, "方案一：音频处理器套装", "BOB2", "数字音频扩展接口", "输出卡通道不足时选配，单台 8 通道输出", "无数量限制", "仅当输出卡通道总数无法满足扬声器数量时选配"],
    [5, "方案二：数字调音台套装", "SoundCraft Impact", "数字调音台", "1 台", "提供 16 个模拟通道输出；若扬声器总数量 > 16（含超低），则本套装不可选", "口径已确认"],
]
for r, row in enumerate(route_rows, 3):
    for c, val in enumerate(row, 1):
        ws6.cell(row=r, column=c, value=val)
    apply_body_style(ws6, r, len(h6), input_cols={3, 4, 5, 6, 7}, wrap_cols={4, 5, 6, 7}, height=46)
for i, w in enumerate([7, 24, 24, 20, 32, 44, 28], 1):
    ws6.column_dimensions[get_column_letter(i)].width = w
ws6.freeze_panes = "C3"
ws6.auto_filter.ref = "A1:G7"


# ============================================================
# Sheet 9: 沉浸声引擎
# ============================================================
ws7 = wb.create_sheet("沉浸声引擎")
ws7.sheet_properties.tabColor = xl_color("#534AB7")
h7 = ["序号", "套装类型", "产品", "描述", "数量", "备注"]
for i, h in enumerate(h7, 1):
    ws7.cell(row=1, column=i, value=h)
style_header(ws7, 1, len(h7))
para(ws7, 2, "三套方案任选其一（互斥）。选择依据流程未写明，暂按用户手动选择实现。「产品」= 品牌+型号，「描述」= 该产品说明。数量固定不可修改。", len(h7), 24)
ws7.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(h7))
for c in range(1, len(h7) + 1):
    ws7.cell(row=2, column=c).border = BORDER
engine_rows = [
    [1, "旗舰套装（硬件版）", "SuperFLUX Dimension9", "沉浸声核心主机", "1 台", ""],
    [2, "旗舰套装（硬件版）", "Core 128/256", "核心处理器", "1 台", "128 / 256 为两种规格，请确认如何选"],
    [3, "旗舰套装（软件版）", "SPAT Revolution Ultimate", "沉浸声创作软件", "1 套", "描述为行业通用叫法，请校对"],
    [4, "旗舰套装（软件版）", "WFS Plugin", "算法扩展", "1 套", ""],
    [5, "专业套装", "SuperFLUX Dimension6", "沉浸声主机", "1 台", ""],
]
for r, row in enumerate(engine_rows, 3):
    for c, val in enumerate(row, 1):
        ws7.cell(row=r, column=c, value=val)
    apply_body_style(ws7, r, len(h7), input_cols={2, 3, 4, 5, 6}, wrap_cols={4, 6}, height=30)
for i, w in enumerate([7, 22, 24, 20, 12, 34], 1):
    ws7.column_dimensions[get_column_letter(i)].width = w
ws7.freeze_panes = "C3"
ws7.auto_filter.ref = "A1:F7"


# ============================================================
# Sheet 10: 匹配规则表
# ============================================================
ws8 = wb.create_sheet("匹配规则表")
ws8.sheet_properties.tabColor = xl_color("#A32D2D")
h8 = ["规则ID", "所属步骤", "规则名称", "规则类型", "条件（IF）", "结果（THEN）", "审核状态", "备注"]
for i, h in enumerate(h8, 1):
    ws8.cell(row=1, column=i, value=h)
style_header(ws8, 1, len(h8))
rule_rows = [
    ["R01", "① 场景", "两种基础场景", "硬约束", "用户选择场景", "仅镜框式舞台 / 开放式舞台可选", "已确认", ""],
    ["R02", "② 全频", "场景匹配全频型号", "硬约束", "场景 = 镜框式舞台", "可选 VRX32-LA（≥15）、PRX935（≥5）", "已确认", ""],
    ["R03", "② 全频", "场景匹配全频型号", "硬约束", "场景 = 开放式舞台", "可选 PRX-912（≥18）、EON712（≥9）", "已确认", ""],
    ["R04", "③ 超低", "超低强制绑定", "硬约束", "已选全频 = VRX32-LA", "超低唯一为 VRX918S", "已确认", ""],
    ["R05", "③ 超低", "超低强制绑定", "硬约束", "已选全频 = PRX935", "超低唯一为 PRX918XLF", "已确认", ""],
    ["R06", "③ 超低", "超低强制绑定", "硬约束", "已选全频 = PRX-912", "超低唯一为 PRX918XLF", "已确认", ""],
    ["R07", "③ 超低", "超低强制绑定", "硬约束", "已选全频 = EON712", "超低唯一为 EON718S", "已确认", ""],
    ["R08", "③ 超低", "超低数量规则", "软提示", "选定超低型号", "数量客户自填，默认推荐值（VRX918S 5 / PRX918XLF：镜框式 4、开放式 6 / EON718S 2）", "已确认", "未绑定的超低型号行已删除"],
    ["R09", "④ 功放", "有源跳过功放", "流程跳转", "全频 + 超低均为有源", "跳过步骤④", "已确认", ""],
    ["R10", "④ 功放", "无源选功放", "硬约束", "配置含无源扬声器", "调用「功放计算」表，可选结论为「可选」的功放", "已确认", "两款功放由公式自动判断"],
    ["R17", "④ 功放", "单通道优先", "硬约束", "单通道与桥接的功率均满足需求", "自动选单通道（台数少一半、成本低、接线简单）", "已确认", "V4 新增；用户确认口径"],
    ["R18", "④ 功放", "2Ω 禁止桥接", "硬约束", "扬声器阻抗 = 2Ω", "桥接判为禁止，仅可用单通道模式", "已确认", "V4 新增；避免每通道 1Ω 负载"],
    ["R11", "⑤ 路由", "有源触发信号路由", "流程跳转", "配置含 ≥1 只有源扬声器", "进入方案一 / 方案二选择", "已确认", ""],
    ["R12", "⑤ 方案一", "输入卡必配", "硬约束", "选择方案一", "BLU-806DA ×1 + 输入卡 ×1（必配）", "已确认", ""],
    ["R13", "⑤ 方案一", "输出卡数量", "硬约束", "选择方案一", "每张 4 通道接 4 只；输出卡 + 输入卡 ≤ 4 张（输出卡 ≤ 3）", "已确认", "数量按全频+超低合计"],
    ["R14", "⑤ 方案一", "BOB2 补充", "软提示", "输出卡通道数 < 扬声器数量", "选配 BOB2，每台 8 通道，无数量限制", "已确认", ""],
    ["R15", "⑤ 方案二", "调音台通道限制", "硬约束", "扬声器总数量（含超低）> 16", "方案二不可选（隐藏）", "已确认", ""],
    ["R16", "⑥ 引擎", "三套引擎三选一", "硬约束", "用户选择套装", "旗舰硬件版 / 旗舰软件版 / 专业套装（互斥）", "已确认", ""],
]
for r, row in enumerate(rule_rows, 2):
    for c, val in enumerate(row, 1):
        ws8.cell(row=r, column=c, value=val)
    apply_body_style(ws8, r, len(h8), input_cols={7}, wrap_cols={5, 6, 8}, height=32)
for i, w in enumerate([10, 16, 20, 12, 36, 50, 11, 28], 1):
    ws8.column_dimensions[get_column_letter(i)].width = w
ws8.freeze_panes = "C2"
ws8.auto_filter.ref = "A1:H19"
dv_rtype = DataValidation(type="list", formula1='"硬约束,软提示,流程跳转"', allow_blank=True)
dv_rstatus = DataValidation(type="list", formula1='"待确认,已确认,需修改"', allow_blank=True)
ws8.add_data_validation(dv_rtype)
ws8.add_data_validation(dv_rstatus)
dv_rtype.add("D2:D19")
dv_rstatus.add("G2:G19")
ws8.conditional_formatting.add("G2:G19", FormulaRule(formula=['$G2="待确认"'], fill=PatternFill("solid", fgColor=XL_YELLOW_FILL), font=Font(color=XL_YELLOW_TEXT)))
ws8.conditional_formatting.add("G2:G19", FormulaRule(formula=['$G2="已确认"'], fill=PatternFill("solid", fgColor=XL_GREEN_FILL), font=Font(color=XL_GREEN_TEXT)))
ws8.conditional_formatting.add("D2:D19", FormulaRule(formula=['$D2="硬约束"'], fill=PatternFill("solid", fgColor=XL_ORANGE_FILL), font=Font(color=XL_RED_TEXT)))
ws8.conditional_formatting.add("D2:D19", FormulaRule(formula=['$D2="流程跳转"'], fill=PatternFill("solid", fgColor=XL_GREEN_FILL), font=Font(color=XL_GREEN_TEXT)))

wb.save("/Users/gongjie/Documents/WorkBuddyProject/test/FLUX沉浸声_第0期数据与规则模板_V5.xlsx")
print("saved")
