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
ws0["A2"] = "本次更新（第三轮修订）：商用配置固定绑定 Crown ComTech-D 且数量手填；商用市场全部设备数量手填；仅商用配置下路由两套装恒可选，其余情况方案二受 16 只上限约束"
ws0["A2"].font = SUB_FONT
ws0["A2"].fill = PatternFill("solid", fgColor=XL_PRIMARY)
ws0["A2"].alignment = LEFT
ws0.row_dimensions[2].height = 24

section(ws0, 4, "一、V5 相比 V4 改了什么")
changes = [
    "① 场景改名并新增「商用场景」；全频 8 款、绑定 8 条（超低 / 吸顶）、功放 3 款。",
    "② 全频 / 绑定表新增「描述」列（留空待填）；绑定表新增「类别」列区分超低与吸顶。",
    "③ 功放选型新增「适用配置」「数量规则」列：Crown ComTech-D 为商用套装专用，数量手动填写。",
    "④ 信号路由：仅商用配置（商用场景 或 全频含 COL800）两套装恒可选；其余情况方案二仍受扬声器总数 > 16 不可选的上限约束。",
    "⑤ 匹配规则表扩至 26 条：新增 R24（商用功放固定绑定）、R25（商用市场全部手填）、R26（商用配置 ④⑤ 均显示）；R15 按用户第三轮意见修订。",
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

section(ws0, 11, "二、请优先校对这些待确认项")
para(ws0, 12, "★ 待校对：新增型号的功率 / 声压级 / 阻抗、COL800 与 CBT50 最小数量、ComTech-D 参数均为参考值或留空，详见「待确认清单」。", 6)
para(ws0, 13, "★ 待审核：规则 R19–R26（吸顶绑定、商用功放固定绑定、商用市场全部手填、商用配置路由两套装恒可选）请审核后再进入网页适配。", 6)

section(ws0, 15, "三、工作表导航")
nav = [
    ("待确认清单", "★ 先看：8 项待校对 + 3 项已确认"),
    ("应用场景", "3 种场景（含新增商用场景）"),
    ("主扩全频扬声器", "8 款型号 → 场景 / 最小数量 / 描述 / 功率/声压级"),
    ("超低绑定", "8 条强制绑定（超低 + 吸顶）+ 推荐数量"),
    ("功放选型", "三款功放 + 适用配置 / 数量规则（可改）"),
    ("功放计算", "★ 演出市场：单通道/桥接自动判断 + 台数计算"),
    ("信号路由", "仅商用配置两套装恒可选；其余情况方案二受 16 只上限"),
    ("沉浸声引擎", "三套引擎套装（商用市场数量手填）"),
    ("匹配规则表", "26 条判断逻辑的审核清单"),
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
    [1, "②③ 扬声器", "新增型号（VRX932-LA / VRX932-LAP / COL800 / CBT50 / Control 400 / 8128）的功率、最大声压级、阻抗未给官方数值，表中为参考值。", "数值进入功放计算，影响选型", "请按官方规格书校对「主扩全频扬声器」「超低绑定」对应行", "待确认"],
    [2, "②③ 数量", "COL800、CBT50 的最小建议数量为「？ 只起」，吸顶推荐数量为「待定」。", "影响数量计算与绑定默认值", "请补充具体数字", "待确认"],
    [3, "② 驱动类型", "VRX932-LAP 按有源、COL800 / CBT50 按无源推断（均无明确说明）。", "决定跳过功放还是进入路由", "请确认三款型号的有源/无源属性", "待确认"],
    [4, "④ 功放", "Crown ComTech-D 的通道数与各阻抗功率未提供，暂参照 DCi 4|1250DA 填参考值。", "影响功放选型", "请按官方规格书校对「功放选型」第 4 行", "待确认"],
    [5, "⑤ 规则", "新增规则 R19–R26（吸顶绑定、商用功放固定绑定、商用市场全部手填、商用配置路由两套装恒可选）待审核。", "影响步骤③④⑤的绑定、数量与显示", "请本次审核后确认", "待确认"],
    [6, "③④⑤ 口径", "「商用配置」按「场景 = 商用场景 或 已选全频含 COL800」判定，因此演出市场（开放式舞台）下的「商用套装JBL COL800」也计入。", "决定是否走商用功放绑定与全手填", "请确认是否包含演出市场下的商用套装 COL800", "待确认"],
    [7, "⑥ 引擎", "商用市场「全部设备数量手动填写」是否包含沉浸声引擎套装（原口径为数量固定不可修改）。", "决定引擎数量是否放开手填", "规则 R25 暂按放开手填写入，请确认", "待确认"],
    [8, "④⑤ 适用范围", "演出市场（镜框式 / 开放式）暂按原有口径：功放台数自动试算、输出卡 / BOB2 自动数量、引擎数量固定。", "影响演出市场数量计算", "如需演出市场也全部手填，请说明", "待确认"],
    [9, "④ 功放", "功率余量系数默认 1.5（可改）。", "决定所需每通道功率", "已放在「功放计算」B8，按需修改", "已确认"],
    [10, "④ 功放", "单通道/桥接自动判断：两者都满足时优先单通道；2Ω 阻抗禁止桥接。", "决定功放模式与所需台数", "已写入「功放计算」表与规则 R17/R18", "已确认"],
    [11, "⑤ 路由", "仅「商用场景 或 全频含 COL800」时两套装恒可选；其余情况方案二仍受扬声器总数 > 16 不可选（2026-12-01 用户第三轮修订）。", "决定路由方案是否可选", "已写入规则 R15 与「信号路由」表；原「所有场景恒可选」口径作废", "已确认"],
]
for r, row in enumerate(q_rows, 2):
    for c, val in enumerate(row, 1):
        wsq.cell(row=r, column=c, value=val)
    apply_body_style(wsq, r, len(q_headers), input_cols={6}, wrap_cols={3, 4, 5}, height=54)

for i, w in enumerate([7, 16, 54, 26, 42, 11], 1):
    wsq.column_dimensions[get_column_letter(i)].width = w
wsq.freeze_panes = "C2"
wsq.auto_filter.ref = "A1:F12"
dv_status = DataValidation(type="list", formula1='"待确认,已确认,需修改"', allow_blank=True)
wsq.add_data_validation(dv_status)
dv_status.add("F2:F12")
wsq.conditional_formatting.add("F2:F12", FormulaRule(formula=['$F2="待确认"'], fill=PatternFill("solid", fgColor=XL_YELLOW_FILL), font=Font(color=XL_YELLOW_TEXT)))
wsq.conditional_formatting.add("F2:F12", FormulaRule(formula=['$F2="已确认"'], fill=PatternFill("solid", fgColor=XL_GREEN_FILL), font=Font(color=XL_GREEN_TEXT)))
wsq.conditional_formatting.add("F2:F12", FormulaRule(formula=['$F2="需修改"'], fill=PatternFill("solid", fgColor=XL_RED_FILL), font=Font(color=XL_RED_TEXT)))


# ============================================================
# Sheet 3: 应用场景
# ============================================================
ws1 = wb.create_sheet("应用场景")
ws1.sheet_properties.tabColor = xl_color("#1D9E75")
h1 = ["序号", "场景ID", "场景名称", "备注"]
for i, h in enumerate(h1, 1):
    ws1.cell(row=1, column=i, value=h)
style_header(ws1, 1, len(h1))
for r, row in enumerate([
    [1, "SCENE-PROSCENIUM", "演出市场（镜框式舞台）", ""],
    [2, "SCENE-OPEN", "演出市场（开放式舞台）", ""],
    [3, "SCENE-COMMERCIAL", "商用场景", ""],
], 2):
    for c, val in enumerate(row, 1):
        ws1.cell(row=r, column=c, value=val)
    apply_body_style(ws1, r, len(h1), input_cols={2, 3, 4}, wrap_cols={4})
for i, w in enumerate([7, 24, 26, 40], 1):
    ws1.column_dimensions[get_column_letter(i)].width = w
ws1.freeze_panes = "A2"
ws1.auto_filter.ref = "A1:D4"


# ============================================================
# Sheet 4: 主扩全频扬声器
# ============================================================
ws2 = wb.create_sheet("主扩全频扬声器")
ws2.sheet_properties.tabColor = xl_color("#1D9E75")
h2 = ["序号", "应用场景", "可选全频型号", "描述", "最小建议数量", "驱动类型", "额定功率(W)", "最大声压级(dB)", "阻抗(Ω)", "备注"]
for i, h in enumerate(h2, 1):
    ws2.cell(row=1, column=i, value=h)
style_header(ws2, 1, len(h2))
add_comment(ws2.cell(row=1, column=4), "产品说明，后续手动填写；网页「产品说明」列读取本栏。")
add_comment(ws2.cell(row=1, column=7), "有源扬声器填内置功放功率；无源填 AES 额定功率。当前为参考值，请按官方规格书校对。")
add_comment(ws2.cell(row=1, column=8), "厂家标称最大声压级。当前为参考值，请按官方规格书校对。")
add_comment(ws2.cell(row=1, column=9), "无源扬声器填标称阻抗（如 8）；有源填「不适用」。")
spk_rows = [
    [1, "演出市场（镜框式舞台）", "旗舰套装JBL VRX932-LA", "", "15 只起", "无源", 1200, 133, 8, "功率/声压级参考值待核实"],
    [2, "演出市场（镜框式舞台）", "旗舰（有源）套装 JBL VRX932-LAP", "", "15 只起", "有源", 2000, 139, "不适用", "参考值待核实；有源判定待确认"],
    [3, "演出市场（镜框式舞台）", "专业套装JBL PRX935", "", "5 只起", "有源", 2000, 139, "不适用", "参考值待核实"],
    [4, "演出市场（开放式舞台）", "旗舰套装JBL PRX912", "", "18 只起", "有源", 1500, 136, "不适用", "参考值待核实"],
    [5, "演出市场（开放式舞台）", "专业套装JBL EON712", "", "9 只起", "有源", 1300, 127, "不适用", "参考值待核实"],
    [6, "演出市场（开放式舞台）", "商用套装JBL COL800", "", "？ 只起", "无源", 600, 128, 8, "最小数量 / 驱动类型 / 参数待确认"],
    [7, "商用场景", "旗舰套装JBL CBT50", "", "？ 只起", "无源", 600, 128, 8, "最小数量 / 驱动类型 / 参数待确认"],
    [8, "商用场景", "专业套装JBL COL800", "", "？ 只起", "无源", 600, 128, 8, "最小数量 / 驱动类型 / 参数待确认"],
]
for r, row in enumerate(spk_rows, 2):
    for c, val in enumerate(row, 1):
        ws2.cell(row=r, column=c, value=val)
    apply_body_style(ws2, r, len(h2), input_cols=set(range(2, 11)), wrap_cols={4, 10}, height=30)
for i, w in enumerate([7, 26, 32, 30, 14, 11, 14, 16, 11, 34], 1):
    ws2.column_dimensions[get_column_letter(i)].width = w
ws2.freeze_panes = "D2"
ws2.auto_filter.ref = "A1:J9"
dv_scene = DataValidation(type="list", formula1='"演出市场（镜框式舞台）,演出市场（开放式舞台）,商用场景"', allow_blank=True)
dv_drive = DataValidation(type="list", formula1='"有源,无源"', allow_blank=True)
ws2.add_data_validation(dv_scene)
ws2.add_data_validation(dv_drive)
dv_scene.add("B2:B9")
dv_drive.add("F2:F9")


# ============================================================
# Sheet 5: 超低绑定
# ============================================================
ws3 = wb.create_sheet("超低绑定")
ws3.sheet_properties.tabColor = xl_color("#1D9E75")
h3 = ["序号", "已选全频扬声器", "匹配的扬声器型号", "类别", "描述", "绑定方式", "驱动类型", "额定功率(W)", "最大声压级(dB)", "阻抗(Ω)", "推荐数量", "数量规则", "备注"]
for i, h in enumerate(h3, 1):
    ws3.cell(row=1, column=i, value=h)
style_header(ws3, 1, len(h3))
add_comment(ws3.cell(row=1, column=4), "超低 / 吸顶。商用场景或选择 COL800 时绑定吸顶扬声器，其余为超低。")
add_comment(ws3.cell(row=1, column=5), "产品说明，后续手动填写；网页「产品说明」列读取本栏。")
add_comment(ws3.cell(row=1, column=11), "您提供的推荐数量；客户可自行填写任意数量。「待定」表示尚未给出。")
sub_rows = [
    [1, "旗舰套装JBL VRX932-LA", "JBL VRX918S", "超低", "", "强制绑定", "无源", 800, 131, 8, "5 只", "可随意填写", "参考值待核实"],
    [2, "旗舰（有源）套装 JBL VRX932-LAP", "JBL VRX918SP", "超低", "", "强制绑定", "有源", 1000, 133, "不适用", "5 只", "可随意填写", "有源超低；参考值与数量待确认"],
    [3, "专业套装JBL PRX935", "JBL PRX918XLF", "超低", "", "强制绑定", "有源", 2000, 139, "不适用", "4 只", "可随意填写", "镜框式场景 4 只；参数参考值待核实"],
    [4, "旗舰套装JBL PRX912", "JBL PRX918XLF", "超低", "", "强制绑定", "有源", 2000, 139, "不适用", "6 只", "可随意填写", "开放式场景 6 只；参数参考值待核实"],
    [5, "专业套装JBL EON712", "JBL EON718S", "超低", "", "强制绑定", "有源", 1500, 131, "不适用", "2 只", "可随意填写", "参考值待核实"],
    [6, "商用套装JBL COL800", "JBL Control 400", "吸顶", "", "强制绑定", "无源", 100, 120, 8, "待定", "可随意填写", "吸顶扬声器；参数 / 数量待确认"],
    [7, "旗舰套装JBL CBT50", "JBL Control 400", "吸顶", "", "强制绑定", "无源", 100, 120, 8, "待定", "可随意填写", "吸顶扬声器；参数 / 数量待确认"],
    [8, "专业套装JBL COL800", "JBL 8128", "吸顶", "", "强制绑定", "无源", 60, 118, 8, "待定", "可随意填写", "吸顶扬声器；参数 / 数量待确认"],
]
for r, row in enumerate(sub_rows, 2):
    for c, val in enumerate(row, 1):
        ws3.cell(row=r, column=c, value=val)
    apply_body_style(ws3, r, len(h3), input_cols=set(range(2, 14)), wrap_cols={5, 13}, height=32)
for i, w in enumerate([7, 32, 22, 10, 30, 12, 11, 14, 16, 11, 12, 14, 34], 1):
    ws3.column_dimensions[get_column_letter(i)].width = w
ws3.freeze_panes = "D2"
ws3.auto_filter.ref = "A1:M9"
dv_kind = DataValidation(type="list", formula1='"超低,吸顶"', allow_blank=True)
ws3.add_data_validation(dv_kind)
dv_kind.add("D2:D9")


# ============================================================
# Sheet 6: 功放选型
# ============================================================
ws4 = wb.create_sheet("功放选型")
ws4.sheet_properties.tabColor = xl_color("#185FA5")
h4 = ["序号", "功放型号", "通道数", "16Ω(W/路)", "8Ω(W/路)", "4Ω(W/路)", "2Ω(W/路)", "16Ω桥接(W)", "8Ω桥接(W)", "4Ω桥接(W)", "备注", "适用配置", "数量规则"]
for i, h in enumerate(h4, 1):
    ws4.cell(row=1, column=i, value=h)
style_header(ws4, 1, len(h4))
add_comment(ws4.cell(row=1, column=3), "功放每台的物理通道数，仅用于演出市场的自动台数计算。")
add_comment(ws4.cell(row=1, column=12), "通用 = 演出市场由「功放计算」自动试算；商用套装 = 商用配置固定绑定，不参与自动试算。")
add_comment(ws4.cell(row=1, column=13), "自动试算 = 台数按功率 / 阻抗 / 数量公式计算；手动填写 = 数量由用户直接填写。")
amp_rows = [
    [1, "JBL DSi LA4-D", 4, None, 1300, 2200, 1200, None, 4000, 2300, "16Ω 参数未提供", "通用", "自动试算"],
    [2, "Crown DCi 4|1250DA", 4, 625, 1250, 1250, 1250, 2500, 2500, 2500, "", "通用", "自动试算"],
    [3, "Crown ComTech-D", 4, 625, 1250, 1250, 1250, 2500, 2500, 2500, "参数暂参照 DCi 4|1250DA，待官方规格书校对", "商用套装", "手动填写"],
]
for r, row in enumerate(amp_rows, 2):
    for c, val in enumerate(row, 1):
        ws4.cell(row=r, column=c, value=val)
    apply_body_style(ws4, r, len(h4), input_cols=set(range(2, 14)), wrap_cols={11, 12, 13}, height=30)
for i, w in enumerate([7, 24, 10, 13, 13, 13, 13, 15, 15, 15, 22, 14, 14], 1):
    ws4.column_dimensions[get_column_letter(i)].width = w
ws4.freeze_panes = "C2"
ws4.auto_filter.ref = "A1:M4"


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
    (5, "最大单只扬声器额定功率(W)", 1200, "取无源扬声器中功率最大者；示例为 VRX932-LA 参考值"),
    (6, "无源扬声器总数量", 20, "示例为 VRX932-LA 15只 + VRX918S 5只"),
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
    (19, 4, "'功放选型'!D4", "'功放选型'!E4", "'功放选型'!F4", "'功放选型'!G4", "'功放选型'!H4", "'功放选型'!I4", "'功放选型'!J4", "'功放选型'!C4"),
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

for row, src in [(22, 17), (23, 18), (24, 19)]:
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

para(ws5, 26, "说明：本表按「单只最大功率决定每路功率、总数量决定路数」计算，仅适用于演出市场。商用配置固定绑定 Crown ComTech-D，数量由用户手动填写，不采用本表自动结论（规则 R24/R25）。单通道与桥接同时试算，两者都满足时优先单通道；2Ω 禁止桥接。若系统含多种无源型号且功率差异大，请分组计算或按最大功率统一估算。", 8, 46)

dv_imp = DataValidation(type="list", formula1='"16Ω,8Ω,4Ω,2Ω"', allow_blank=True)
ws5.add_data_validation(dv_imp)
dv_imp.add("B7")
ws5.conditional_formatting.add("C17:C19", FormulaRule(formula=['$C17="满足"'], fill=PatternFill("solid", fgColor=XL_GREEN_FILL), font=Font(color=XL_GREEN_TEXT)))
ws5.conditional_formatting.add("C17:C19", FormulaRule(formula=['$C17="不足"'], fill=PatternFill("solid", fgColor=XL_RED_FILL), font=Font(color=XL_RED_TEXT)))
ws5.conditional_formatting.add("F17:F19", FormulaRule(formula=['$F17="满足"'], fill=PatternFill("solid", fgColor=XL_GREEN_FILL), font=Font(color=XL_GREEN_TEXT)))
ws5.conditional_formatting.add("F17:F19", FormulaRule(formula=['$F17="不足"'], fill=PatternFill("solid", fgColor=XL_RED_FILL), font=Font(color=XL_RED_TEXT)))
ws5.conditional_formatting.add("F17:F19", FormulaRule(formula=['$F17="禁止"'], fill=PatternFill("solid", fgColor=XL_YELLOW_FILL), font=Font(color=XL_YELLOW_TEXT)))
ws5.conditional_formatting.add("F22:F24", FormulaRule(formula=['$F22="可选"'], fill=PatternFill("solid", fgColor=XL_GREEN_FILL), font=Font(color=XL_GREEN_TEXT)))
ws5.conditional_formatting.add("F22:F24", FormulaRule(formula=['$F22="不可选"'], fill=PatternFill("solid", fgColor=XL_RED_FILL), font=Font(color=XL_RED_TEXT)))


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
    [3, "方案一：音频处理器套装", "Analog Output Card", "数字音频输出卡", "演出市场由扬声器数量自动计算，每张 4 通道接 4 只；商用市场手动填写", "输出卡 + 输入卡 ≤ 4 张；输入卡固定 1 张 → 输出卡最多 3 张（12 通道）", "演出市场按全频 + 超低/吸顶合计自动计算；商用市场不做自动计算"],
    [4, "方案一：音频处理器套装", "BOB2", "数字音频扩展接口", "演出市场输出卡通道不足时自动选配，单台 8 通道输出；商用市场手动填写", "无数量限制", "商用市场不做自动计算，数量由用户手动填写"],
    [5, "方案二：数字调音台套装", "SoundCraft Impact", "数字调音台", "1 台", "仅商用配置（商用场景 或 全频含 COL800）两套装恒可选；其余情况扬声器总数（含超低/吸顶）> 16 时方案二不可选（16 通道上限）", "商用市场所有设备数量手动填写；2026-12-01 第三轮修订"],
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
    ["R01", "① 场景", "三种基础场景", "硬约束", "用户选择场景", "仅演出市场（镜框式舞台）/ 演出市场（开放式舞台）/ 商用场景可选", "待确认", "场景改名 + 新增商用场景"],
    ["R02", "② 全频", "场景匹配全频型号", "硬约束", "场景 = 演出市场（镜框式舞台）", "可选 VRX932-LA（≥15）、VRX932-LAP（≥15）、PRX935（≥5）", "待确认", "VRX32-LA 改为 VRX932-LA；新增有源版"],
    ["R03", "② 全频", "场景匹配全频型号", "硬约束", "场景 = 演出市场（开放式舞台）", "可选 PRX912（≥18）、EON712（≥9）、COL800（数量待定）", "待确认", "PRX-912 改为 PRX912；新增 COL800"],
    ["R19", "② 全频", "商用场景全频", "硬约束", "场景 = 商用场景", "可选 CBT50（数量待定）、COL800（数量待定）", "待确认", "本次新增"],
    ["R04", "③ 超低", "超低强制绑定", "硬约束", "已选全频 = 旗舰套装JBL VRX932-LA", "超低唯一为 JBL VRX918S", "待确认", ""],
    ["R05", "③ 超低", "超低强制绑定", "硬约束", "已选全频 = 旗舰（有源）套装 JBL VRX932-LAP", "超低唯一为 JBL VRX918SP", "待确认", "本次新增"],
    ["R06", "③ 超低", "超低强制绑定", "硬约束", "已选全频 = 专业套装JBL PRX935", "超低唯一为 JBL PRX918XLF", "待确认", ""],
    ["R07", "③ 超低", "超低强制绑定", "硬约束", "已选全频 = 旗舰套装JBL PRX912", "超低唯一为 JBL PRX918XLF", "待确认", ""],
    ["R08", "③ 超低", "超低数量规则", "软提示", "选定超低型号", "数量客户自填，默认推荐值（VRX918S 5 / PRX918XLF：镜框式 4、开放式 6 / EON718S 2 / 新增项待定）", "待确认", ""],
    ["R20", "③ 吸顶", "吸顶强制绑定", "硬约束", "已选全频 = 商用套装JBL COL800", "吸顶唯一为 JBL Control 400", "待确认", "本次新增；绑定吸顶而非超低"],
    ["R21", "③ 吸顶", "吸顶强制绑定", "硬约束", "已选全频 = 旗舰套装JBL CBT50", "吸顶唯一为 JBL Control 400", "待确认", "本次新增；绑定吸顶而非超低"],
    ["R22", "③ 吸顶", "吸顶强制绑定", "硬约束", "已选全频 = 专业套装JBL COL800", "吸顶唯一为 JBL 8128", "待确认", "本次新增；绑定吸顶而非超低"],
    ["R23", "③ 吸顶", "吸顶显示口径", "硬约束", "场景 = 商用场景 或 已选全频含 COL800", "步骤③标题与清单分类由「超低」改为「吸顶」", "待确认", "本次新增；需网页显示配合"],
    ["R09", "④ 功放", "有源跳过功放", "流程跳转", "全频 + 绑定扬声器均为有源 且 非商用配置", "跳过步骤④", "待确认", "商用配置按 R26 显示，不受本条限制"],
    ["R10", "④ 功放", "无源选功放", "硬约束", "配置含无源扬声器 且 非商用配置", "调用「功放计算」表，自动试算可选功放与台数", "待确认", "商用配置见 R24/R25"],
    ["R24", "④ 功放", "商用功放固定绑定", "硬约束", "场景 = 商用场景 或 已选全频含 COL800", "功放唯一绑定 Crown ComTech-D（商用套装），数量由用户手动填写，不做功率 / 台数自动试算", "待确认", "2026-12-01 用户确认；本轮新增"],
    ["R25", "③④⑤⑥ 数量", "商用市场全部手填", "硬约束", "商用配置，无论所选全频为旗舰套装或专业套装", "所有设备（全频 / 吸顶 / 功放 / 路由 / 引擎）数量均由用户手动填写或添加，不做自动计算；取消功放台数试算、输出卡 / BOB2 自动数量", "待确认", "2026-12-01 用户确认；演出市场维持原自动口径，见待确认清单第 8 项"],
    ["R26", "④⑤ 流程", "商用配置步骤显示", "流程跳转", "场景 = 商用场景 或 已选全频含 COL800", "步骤④功放与步骤⑤路由均显示，不再按有源 / 无源互斥跳过", "待确认", "★ 与既有 R09/R11 互斥跳转口径冲突，需用户确认"],
    ["R17", "④ 功放", "单通道优先", "硬约束", "单通道与桥接的功率均满足需求", "自动选单通道（台数少一半、成本低、接线简单）", "已确认", "用户确认口径"],
    ["R18", "④ 功放", "2Ω 禁止桥接", "硬约束", "扬声器阻抗 = 2Ω", "桥接判为禁止，仅可用单通道模式", "已确认", "避免每通道 1Ω 负载"],
    ["R11", "⑤ 路由", "有源触发信号路由", "流程跳转", "配置含 ≥1 只有源扬声器 且 非商用配置", "进入方案一 / 方案二选择", "待确认", "商用配置按 R26 显示，不受本条限制"],
    ["R12", "⑤ 方案一", "输入卡必配", "硬约束", "选择方案一", "BLU-806DA ×1 + 输入卡 ×1（必配）", "已确认", ""],
    ["R13", "⑤ 方案一", "输出卡数量", "硬约束", "选择方案一 且 为演出市场", "每张 4 通道接 4 只；输出卡 + 输入卡 ≤ 4 张（输出卡 ≤ 3）", "待确认", "按全频 + 超低/吸顶合计自动算；商用市场按 R25 手填"],
    ["R14", "⑤ 方案一", "BOB2 补充", "软提示", "演出市场，输出卡通道数 < 扬声器数量", "自动选配 BOB2，每台 8 通道，无数量限制", "待确认", "商用市场按 R25 手填，不做自动计算"],
    ["R15", "⑤ 路由", "方案二通道限制与商用豁免", "硬约束", "用户进入步骤⑤", "商用配置（商用场景 或 全频含 COL800）：方案一 / 方案二恒可选；其余情况：扬声器总数（含超低/吸顶）> 16 时方案二不可选，仅方案一可选", "已确认", "2026-12-01 用户第三轮修订；原「所有场景恒可选」口径作废"],
    ["R16", "⑥ 引擎", "三套引擎三选一", "硬约束", "用户选择套装", "旗舰硬件版 / 旗舰软件版 / 专业套装（互斥）", "待确认", "演出市场数量固定；商用市场按 R25 手填（见待确认清单第 7 项）"],
]
for r, row in enumerate(rule_rows, 2):
    for c, val in enumerate(row, 1):
        ws8.cell(row=r, column=c, value=val)
    apply_body_style(ws8, r, len(h8), input_cols={7}, wrap_cols={5, 6, 8}, height=32)
for i, w in enumerate([10, 16, 20, 12, 36, 50, 11, 28], 1):
    ws8.column_dimensions[get_column_letter(i)].width = w
ws8.freeze_panes = "C2"
ws8.auto_filter.ref = "A1:H27"
dv_rtype = DataValidation(type="list", formula1='"硬约束,软提示,流程跳转"', allow_blank=True)
dv_rstatus = DataValidation(type="list", formula1='"待确认,已确认,需修改"', allow_blank=True)
ws8.add_data_validation(dv_rtype)
ws8.add_data_validation(dv_rstatus)
dv_rtype.add("D2:D27")
dv_rstatus.add("G2:G27")
ws8.conditional_formatting.add("G2:G27", FormulaRule(formula=['$G2="待确认"'], fill=PatternFill("solid", fgColor=XL_YELLOW_FILL), font=Font(color=XL_YELLOW_TEXT)))
ws8.conditional_formatting.add("G2:G27", FormulaRule(formula=['$G2="已确认"'], fill=PatternFill("solid", fgColor=XL_GREEN_FILL), font=Font(color=XL_GREEN_TEXT)))
ws8.conditional_formatting.add("D2:D27", FormulaRule(formula=['$D2="硬约束"'], fill=PatternFill("solid", fgColor=XL_ORANGE_FILL), font=Font(color=XL_RED_TEXT)))
ws8.conditional_formatting.add("D2:D27", FormulaRule(formula=['$D2="流程跳转"'], fill=PatternFill("solid", fgColor=XL_GREEN_FILL), font=Font(color=XL_GREEN_TEXT)))

wb.save("/Users/gongjie/Documents/WorkBuddyProject/test/FLUX沉浸声_第0期数据与规则模板_V5.xlsx")
print("saved")
