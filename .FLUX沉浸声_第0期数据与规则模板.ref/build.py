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
LIGHT_FILL = PatternFill("solid", fgColor=XL_LIGHT)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)

wb = Workbook()
wb.properties.title = "FLUX沉浸声_第0期数据与规则模板"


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
    cm.width = 270
    cm.height = 110
    cell.comment = cm


def apply_body_style(ws, r, ncols, input_cols=None, wrap_cols=None, height=30):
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
ws0["A1"] = "FLUX 沉浸声系统 · 第一阶段配单数据与规则模板（待审核）"
ws0["A1"].font = TITLE_FONT
ws0["A1"].fill = PatternFill("solid", fgColor=XL_PRIMARY_DARK)
ws0["A1"].alignment = CENTER
ws0.row_dimensions[1].height = 36
ws0.merge_cells("A2:F2")
ws0["A2"] = "依据您提供的 6 步配单流程整理 · 请先审阅「待确认清单」，再逐表核对数据与规则"
ws0["A2"].font = SUB_FONT
ws0["A2"].fill = PatternFill("solid", fgColor=XL_PRIMARY)
ws0["A2"].alignment = LEFT
ws0.row_dimensions[2].height = 24

section(ws0, 4, "一、这份模板是做什么的")
para(ws0, 5, "您描述的配单逻辑已经很完整。这份模板把流程拆成两类内容：①「数据表」记录每一步的可选产品、数量与绑定关系；②「匹配规则表」把判断逻辑写成可审核的条目。确认后，网站就照此实现，无需您懂编程。", 46)
para(ws0, 6, "请重点看「待确认清单」——里面有 6 处流程描述中未写明、但会直接影响系统判断的点，需要您拍板。尤其第 1 项（扬声器有源/无源），它决定选功放还是选信号路由。", 40)

section(ws0, 8, "二、配单流程概览（您提供的 6 步）")
steps = [
    "① 应用场景选择：镜框式舞台 / 开放式舞台",
    "② 主扩全频扬声器：按场景匹配型号 + 最小配置数量",
    "③ 超低频扬声器：与所选全频强制一对一绑定",
    "④ 功率放大器：有源扬声器跳过；无源扬声器按功率/数量选网络数字功放（带 DSP）",
    "⑤ 信号路由设备：仅当配置含「有源扬声器」时触发，二选一方案",
    "⑥ 沉浸声核心引擎：旗舰硬件版 / 旗舰软件版 / 专业套装，三选一",
]
for i, s in enumerate(steps):
    r = 9 + i
    ws0.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws0.cell(row=r, column=1)
    c.value = s
    c.font = BODY_FONT
    c.alignment = LEFT
    c.fill = LIGHT_FILL
    for cc in range(1, 7):
        ws0.cell(row=r, column=cc).border = BORDER
    ws0.row_dimensions[r].height = 22

section(ws0, 16, "三、工作表导航")
nav = [
    ("待确认清单", "★ 请先审这里：6 处需您拍板的逻辑点"),
    ("应用场景", "2 种基础场景"),
    ("主扩全频扬声器", "场景 → 可选型号 → 最小数量"),
    ("超低绑定", "全频 → 超低 强制绑定关系"),
    ("功放选型", "有源跳过 / 无源可选功放型号"),
    ("信号路由", "方案一、方案二的组件与数量约束"),
    ("沉浸声引擎", "三套引擎套装的构成"),
    ("匹配规则表", "全部判断逻辑的审核清单"),
]
for i, (name, desc) in enumerate(nav):
    r = 17 + i
    ws0.cell(row=r, column=1, value=name).font = BOLD_FONT
    ws0.cell(row=r, column=1).alignment = LEFT
    ws0.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
    ws0.cell(row=r, column=2, value=desc).font = BODY_FONT
    ws0.cell(row=r, column=2).alignment = LEFT
    for c in range(1, 7):
        ws0.cell(row=r, column=c).border = BORDER
    ws0.row_dimensions[r].height = 22

section(ws0, 26, "四、填写约定")
para(ws0, 27, "浅蓝底单元格 = 可填写区；带下拉箭头的列请从列表选择。带 * 为必填。示例数据仅供参照，正式数据请以官方规格书为准。", 24)


# ============================================================
# Sheet 2: 待确认清单
# ============================================================
wsq = wb.create_sheet("待确认清单")
wsq.sheet_properties.tabColor = xl_color("#C00000")
q_headers = ["编号", "环节", "问题（流程描述中未写明 / 存疑之处）", "影响", "我的建议做法", "状态"]
for i, h in enumerate(q_headers, 1):
    wsq.cell(row=1, column=i, value=h)
style_header(wsq, 1, len(q_headers))

q_rows = [
    [1, "④ 功放 / ⑤ 信号路由", "扬声器的「有源 / 无源」属性：VRX32-LA、VRX918S 通常无源；PRX935、PRX-912、ENON712、PRX918XLF、EON718S 通常为有源。请确认。", "决定走④选功放还是⑤选信号路由，是最关键的分支条件", "在「主扩全频扬声器」「超低绑定」表中已按上述推断预填，请逐行改「驱动类型」列", "待确认"],
    [2, "② / ③ 型号拼写", "第②步写「JBL ENON712」，第③步写「JBL EON718S」。型号前缀不一致（ENON vs EON），请确认正确型号。", "影响产品库唯一编号与资料匹配", "统一为官方型号（疑为 JBL EON712）", "待确认"],
    [3, "③ 超低数量", "流程只给了全频的最小数量，未说明每个全频型号配几只超低（1 只？按全频数量 1:1？）。", "影响扬声器总数，进而影响⑤的通道数计算", "暂按「超低数量 = 全频数量」预估，请确认", "待确认"],
    [4, "⑤ 信号路由数量口径", "「数字音频输出卡数量由扬声器数量决定」——这里的「扬声器数量」指全频、超低、还是两者合计？", "直接影响输出卡张数与 BOB2 是否选配", "建议按「全频 + 超低合计通道数」计算", "待确认"],
    [5, "④ 功放选型规则", "无源扬声器配功放时，仅有 2 个功放型号可选，但未写明按什么规则在两者间选择（功率缺口？通道数？）。", "决定无源场景能否自动选出功放", "建议先按「通道数满足 + 功率 ≥ 扬声器额定功率×余量」过滤，两者都满足则并列可选", "待确认"],
    [6, "⑤ 方案二限制口径", "「若扬声器总数量超过 16 个，则此套装不作为可选项」——总数是否含超低？另外方案一输出卡 + 输入卡 ≤ 4 张，请确认理解无误。", "决定调音台套装是否可选、输出卡上限", "建议总数含超低；方案一输入卡固定 1 张，故输出卡最多 3 张（12 通道），不足部分用 BOB2 补", "待确认"],
]
for r, row in enumerate(q_rows, 2):
    for c, val in enumerate(row, 1):
        wsq.cell(row=r, column=c, value=val)
    apply_body_style(wsq, r, len(q_headers), input_cols={6}, wrap_cols={3, 4, 5}, height=56)

for i, w in enumerate([7, 18, 52, 30, 46, 11], 1):
    wsq.column_dimensions[get_column_letter(i)].width = w
wsq.freeze_panes = "C2"
wsq.auto_filter.ref = "A1:F7"
dv_status = DataValidation(type="list", formula1='"待确认,已确认,需修改"', allow_blank=True)
wsq.add_data_validation(dv_status)
dv_status.add("F2:F7")
wsq.conditional_formatting.add("F2:F7", FormulaRule(formula=['$F2="待确认"'], fill=PatternFill("solid", fgColor=XL_YELLOW_FILL), font=Font(color=XL_YELLOW_TEXT)))
wsq.conditional_formatting.add("F2:F7", FormulaRule(formula=['$F2="已确认"'], fill=PatternFill("solid", fgColor=XL_GREEN_FILL), font=Font(color=XL_GREEN_TEXT)))
wsq.conditional_formatting.add("F2:F7", FormulaRule(formula=['$F2="需修改"'], fill=PatternFill("solid", fgColor=XL_RED_FILL), font=Font(color=XL_RED_TEXT)))


# ============================================================
# Sheet 3: 应用场景
# ============================================================
ws1 = wb.create_sheet("应用场景")
ws1.sheet_properties.tabColor = xl_color("#1D9E75")
h1 = ["序号", "场景ID*", "场景名称*", "备注"]
for i, h in enumerate(h1, 1):
    ws1.cell(row=1, column=i, value=h)
style_header(ws1, 1, len(h1))
scene_rows = [
    [1, "SCENE-PROSCENIUM", "镜框式舞台", ""],
    [2, "SCENE-OPEN", "开放式舞台", ""],
]
for r, row in enumerate(scene_rows, 2):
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
h2 = ["序号", "应用场景*", "可选全频型号*", "最小建议数量", "驱动类型*", "备注"]
for i, h in enumerate(h2, 1):
    ws2.cell(row=1, column=i, value=h)
style_header(ws2, 1, len(h2))
add_comment(ws2.cell(row=1, column=5), "有源 / 无源。决定配单走④功放还是⑤信号路由——请务必核对，见「待确认清单」第1项。")
spk_rows = [
    [1, "镜框式舞台", "JBL VRX32-LA", "15 只起", "无源（推断，待确认）", "线阵；请确认驱动类型与最小数量"],
    [2, "镜框式舞台", "JBL PRX935", "5 只起", "有源（推断，待确认）", ""],
    [3, "开放式舞台", "JBL PRX-912", "18 只起", "有源（推断，待确认）", ""],
    [4, "开放式舞台", "JBL ENON712", "9 只起", "有源（推断，待确认）", "型号拼写待确认，疑为 JBL EON712"],
]
for r, row in enumerate(spk_rows, 2):
    for c, val in enumerate(row, 1):
        ws2.cell(row=r, column=c, value=val)
    apply_body_style(ws2, r, len(h2), input_cols={2, 3, 4, 5, 6}, wrap_cols={6}, height=34)
for i, w in enumerate([7, 16, 20, 14, 22, 42], 1):
    ws2.column_dimensions[get_column_letter(i)].width = w
ws2.freeze_panes = "B2"
ws2.auto_filter.ref = "A1:F5"
dv_scene = DataValidation(type="list", formula1='"镜框式舞台,开放式舞台"', allow_blank=True)
dv_drive = DataValidation(type="list", formula1='"有源,无源,有源（推断，待确认）,无源（推断，待确认）"', allow_blank=True)
ws2.add_data_validation(dv_scene)
ws2.add_data_validation(dv_drive)
dv_scene.add("B2:B5")
dv_drive.add("E2:E5")


# ============================================================
# Sheet 5: 超低绑定
# ============================================================
ws3 = wb.create_sheet("超低绑定")
ws3.sheet_properties.tabColor = xl_color("#1D9E75")
h3 = ["序号", "已选全频扬声器*", "匹配的超低频型号*", "绑定方式", "驱动类型", "建议数量", "备注"]
for i, h in enumerate(h3, 1):
    ws3.cell(row=1, column=i, value=h)
style_header(ws3, 1, len(h3))
add_comment(ws3.cell(row=1, column=3), "强制一对一绑定：选定全频后，超低型号随之唯一确定，客户不可改。")
add_comment(ws3.cell(row=1, column=6), "流程未写明超低数量，此处为预估，请按「待确认清单」第3项确认。")
sub_rows = [
    [1, "JBL VRX32-LA", "JBL VRX918S", "强制绑定", "无源（推断）", "待确认", ""],
    [2, "JBL PRX935", "JBL PRX918XLF", "强制绑定", "有源（推断）", "待确认", ""],
    [3, "JBL PRX-912", "JBL PRX918XLF", "强制绑定", "有源（推断）", "待确认", ""],
    [4, "JBL ENON712", "JBL EON718S", "强制绑定", "有源（推断）", "待确认", "全频型号拼写待确认"],
]
for r, row in enumerate(sub_rows, 2):
    for c, val in enumerate(row, 1):
        ws3.cell(row=r, column=c, value=val)
    apply_body_style(ws3, r, len(h3), input_cols={2, 3, 5, 6, 7}, wrap_cols={7}, height=32)
for i, w in enumerate([7, 20, 22, 12, 16, 12, 34], 1):
    ws3.column_dimensions[get_column_letter(i)].width = w
ws3.freeze_panes = "B2"
ws3.auto_filter.ref = "A1:G5"


# ============================================================
# Sheet 6: 功放选型
# ============================================================
ws4 = wb.create_sheet("功放选型")
ws4.sheet_properties.tabColor = xl_color("#185FA5")
h4 = ["序号", "适用条件*", "可选功放型号*", "类型", "关键参数（待补）", "选择规则", "备注"]
for i, h in enumerate(h4, 1):
    ws4.cell(row=1, column=i, value=h)
style_header(ws4, 1, len(h4))
para(ws4, 2, "逻辑：若所选扬声器（全频 + 超低）均为有源 → 跳过本步骤；若含无源扬声器 → 按下表选择网络数字功放（带 DSP）。具体在两款间如何选，见「待确认清单」第 5 项。", len(h4), 42)
ws4.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(h4))
for c in range(1, len(h4) + 1):
    ws4.cell(row=2, column=c).border = BORDER
amp_rows = [
    [1, "含无源扬声器", "Crown DCI 4|1250DA", "网络数字功放（带 DSP）", "待补：4通道 / 每通道功率 @ 阻抗", "待确认", ""],
    [2, "含无源扬声器", "JBL DSI LA4-D", "网络数字功放（带 DSP）", "待补：4通道 / 每通道功率 @ 阻抗", "待确认", ""],
    [3, "全部为有源扬声器", "（跳过此步骤）", "无需外接功放", "—", "自动跳过", "有源扬声器内置功放"],
]
for r, row in enumerate(amp_rows, 3):
    for c, val in enumerate(row, 1):
        ws4.cell(row=r, column=c, value=val)
    apply_body_style(ws4, r, len(h4), input_cols={5, 6, 7}, wrap_cols={5, 6, 7}, height=38)
for i, w in enumerate([7, 18, 24, 24, 34, 16, 30], 1):
    ws4.column_dimensions[get_column_letter(i)].width = w
ws4.freeze_panes = "B3"
ws4.auto_filter.ref = "A1:G5"


# ============================================================
# Sheet 7: 信号路由
# ============================================================
ws5 = wb.create_sheet("信号路由")
ws5.sheet_properties.tabColor = xl_color("#185FA5")
h5 = ["序号", "方案", "组件", "数量规则", "约束条件", "备注"]
for i, h in enumerate(h5, 1):
    ws5.cell(row=1, column=i, value=h)
style_header(ws5, 1, len(h5))
para(ws5, 2, "触发条件：仅当系统配置包含「有源扬声器」时，才进入本步骤；二选一方案。", len(h5), 24)
ws5.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(h5))
for c in range(1, len(h5) + 1):
    ws5.cell(row=2, column=c).border = BORDER
route_rows = [
    [1, "方案一：音频处理器套装", "BSS BLU-806DA 网络数字音频处理器", "1 台", "核心设备", ""],
    [2, "方案一：音频处理器套装", "Analog Input Card 数字音频输入卡", "1 张（必配）", "必配组件", ""],
    [3, "方案一：音频处理器套装", "Analog Output Card 数字音频输出卡", "由扬声器数量决定，每张 4 通道接 4 只", "输出卡张数 + 输入卡张数 ≤ 4 张；输入卡固定 1 张 → 输出卡最多 3 张（12 通道）", "数量口径见「待确认清单」第4项"],
    [4, "方案一：音频处理器套装", "BOB2 数字音频扩展接口", "输出卡通道不足时选配，单台 8 通道输出", "无数量限制", "仅当输出卡通道总数无法满足扬声器数量时选配"],
    [5, "方案二：数字调音台套装", "SoundCraft Impact 数字调音台", "1 台", "提供 16 个模拟通道输出；若扬声器总数量 > 16，则本套装不作为可选项", "总数口径见「待确认清单」第6项"],
]
for r, row in enumerate(route_rows, 3):
    for c, val in enumerate(row, 1):
        ws5.cell(row=r, column=c, value=val)
    apply_body_style(ws5, r, len(h5), input_cols={4, 5, 6}, wrap_cols={3, 4, 5, 6}, height=48)
for i, w in enumerate([7, 24, 34, 32, 44, 30], 1):
    ws5.column_dimensions[get_column_letter(i)].width = w
ws5.freeze_panes = "B3"
ws5.auto_filter.ref = "A1:F7"


# ============================================================
# Sheet 8: 沉浸声引擎
# ============================================================
ws6 = wb.create_sheet("沉浸声引擎")
ws6.sheet_properties.tabColor = xl_color("#534AB7")
h6 = ["序号", "套装类型*", "包含设备 / 软件组件*", "数量", "备注"]
for i, h in enumerate(h6, 1):
    ws6.cell(row=1, column=i, value=h)
style_header(ws6, 1, len(h6))
para(ws6, 2, "三套方案任选其一（互斥）。选择依据流程未写明，暂按用户手动选择实现。", len(h6), 24)
ws6.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(h6))
for c in range(1, len(h6) + 1):
    ws6.cell(row=2, column=c).border = BORDER
engine_rows = [
    [1, "旗舰套装（硬件版）", "SuperFLUX Dimension9 沉浸声核心主机", "1 台", ""],
    [2, "旗舰套装（硬件版）", "Core 128/256 核心处理器", "1 台", "128 / 256 为两种规格，请确认如何选"],
    [3, "旗舰套装（软件版）", "SPAT Revolution Ultimate", "1 套", ""],
    [4, "旗舰套装（软件版）", "算法扩展 WFS Plugin", "1 套", ""],
    [5, "专业套装", "SuperFLUX Dimension6 沉浸声主机", "1 台", ""],
]
for r, row in enumerate(engine_rows, 3):
    for c, val in enumerate(row, 1):
        ws6.cell(row=r, column=c, value=val)
    apply_body_style(ws6, r, len(h6), input_cols={2, 3, 4, 5}, wrap_cols={3, 5}, height=32)
for i, w in enumerate([7, 22, 46, 12, 34], 1):
    ws6.column_dimensions[get_column_letter(i)].width = w
ws6.freeze_panes = "B3"
ws6.auto_filter.ref = "A1:E7"


# ============================================================
# Sheet 9: 匹配规则表
# ============================================================
ws7 = wb.create_sheet("匹配规则表")
ws7.sheet_properties.tabColor = xl_color("#A32D2D")
h7 = ["规则ID", "所属步骤", "规则名称", "规则类型", "条件（IF）", "结果（THEN）", "审核状态", "备注"]
for i, h in enumerate(h7, 1):
    ws7.cell(row=1, column=i, value=h)
style_header(ws7, 1, len(h7))
add_comment(ws7.cell(row=1, column=4), "硬约束：不满足就隐藏产品；软提示：保留但给出警告；流程跳转：决定是否跳过某一步。")
rule_rows = [
    ["R01", "① 场景", "两种基础场景", "硬约束", "用户选择场景", "仅镜框式舞台 / 开放式舞台可选", "待确认", ""],
    ["R02", "② 全频", "场景匹配全频型号", "硬约束", "场景 = 镜框式舞台", "可选 VRX32-LA（≥15）、PRX935（≥5）", "待确认", ""],
    ["R03", "② 全频", "场景匹配全频型号", "硬约束", "场景 = 开放式舞台", "可选 PRX-912（≥18）、ENON712（≥9）", "待确认", ""],
    ["R04", "③ 超低", "超低强制绑定", "硬约束", "已选全频 = VRX32-LA", "超低唯一为 VRX918S", "待确认", ""],
    ["R05", "③ 超低", "超低强制绑定", "硬约束", "已选全频 = PRX935", "超低唯一为 PRX918XLF", "待确认", ""],
    ["R06", "③ 超低", "超低强制绑定", "硬约束", "已选全频 = PRX-912", "超低唯一为 PRX918XLF", "待确认", ""],
    ["R07", "③ 超低", "超低强制绑定", "硬约束", "已选全频 = ENON712", "超低唯一为 EON718S", "待确认", ""],
    ["R08", "④ 功放", "有源跳过功放", "流程跳转", "全频 + 超低均为有源", "跳过步骤④", "待确认", "依赖「驱动类型」确认"],
    ["R09", "④ 功放", "无源选功放", "硬约束", "配置含无源扬声器", "从 Crown DCI 4|1250DA / JBL DSI LA4-D 中选", "待确认", "两者间选择规则见待确认第5项"],
    ["R10", "⑤ 路由", "有源触发信号路由", "流程跳转", "配置含 ≥1 只有源扬声器", "进入方案一 / 方案二选择", "待确认", ""],
    ["R11", "⑤ 方案一", "输入卡必配", "硬约束", "选择方案一", "BLU-806DA ×1 + 输入卡 ×1（必配）", "待确认", ""],
    ["R12", "⑤ 方案一", "输出卡数量", "硬约束", "选择方案一", "每张 4 通道接 4 只；输出卡 + 输入卡 ≤ 4 张（输出卡 ≤ 3）", "待确认", "数量口径见待确认第4项"],
    ["R13", "⑤ 方案一", "BOB2 补充", "软提示", "输出卡通道数 < 扬声器数量", "选配 BOB2，每台 8 通道，无数量限制", "待确认", ""],
    ["R14", "⑤ 方案二", "调音台通道限制", "硬约束", "扬声器总数量 > 16", "方案二不可选（隐藏）", "待确认", "总数口径见待确认第6项"],
    ["R15", "⑥ 引擎", "三套引擎三选一", "硬约束", "用户选择套装", "旗舰硬件版 / 旗舰软件版 / 专业套装（互斥）", "待确认", ""],
]
for r, row in enumerate(rule_rows, 2):
    for c, val in enumerate(row, 1):
        ws7.cell(row=r, column=c, value=val)
    apply_body_style(ws7, r, len(h7), input_cols={7}, wrap_cols={5, 6, 8}, height=34)
for i, w in enumerate([10, 16, 20, 12, 36, 46, 11, 30], 1):
    ws7.column_dimensions[get_column_letter(i)].width = w
ws7.freeze_panes = "C2"
ws7.auto_filter.ref = "A1:H16"
dv_rtype = DataValidation(type="list", formula1='"硬约束,软提示,流程跳转"', allow_blank=True)
dv_rstatus = DataValidation(type="list", formula1='"待确认,已确认,需修改"', allow_blank=True)
ws7.add_data_validation(dv_rtype)
ws7.add_data_validation(dv_rstatus)
dv_rtype.add("D2:D16")
dv_rstatus.add("G2:G16")
ws7.conditional_formatting.add("G2:G16", FormulaRule(formula=['$G2="待确认"'], fill=PatternFill("solid", fgColor=XL_YELLOW_FILL), font=Font(color=XL_YELLOW_TEXT)))
ws7.conditional_formatting.add("G2:G16", FormulaRule(formula=['$G2="已确认"'], fill=PatternFill("solid", fgColor=XL_GREEN_FILL), font=Font(color=XL_GREEN_TEXT)))
ws7.conditional_formatting.add("G2:G16", FormulaRule(formula=['$G2="需修改"'], fill=PatternFill("solid", fgColor=XL_RED_FILL), font=Font(color=XL_RED_TEXT)))
ws7.conditional_formatting.add("D2:D16", FormulaRule(formula=['$D2="硬约束"'], fill=PatternFill("solid", fgColor=XL_ORANGE_FILL), font=Font(color=XL_RED_TEXT)))
ws7.conditional_formatting.add("D2:D16", FormulaRule(formula=['$D2="流程跳转"'], fill=PatternFill("solid", fgColor=XL_GREEN_FILL), font=Font(color=XL_GREEN_TEXT)))

wb.save("/Users/gongjie/Documents/WorkBuddyProject/test/FLUX沉浸声_第0期数据与规则模板.xlsx")
print("saved")
