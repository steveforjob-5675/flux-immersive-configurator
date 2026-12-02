/**
 * 正式模板（Book1.xlsx）结构映射。换模板时只需改本文件与 assets/export_template.xlsx，
 * 导出组装与填充逻辑无需改动。
 *
 * 模板版式（Sheet1）：
 *   B5 标题 | 第 6 行表头 No/Name/Model/QTY/Remark
 *   数据区从第 7 行开始，按以下四组顺序生成：
 *     D 扬声器 → C 功放 → B 路由 → A 引擎
 *   每组 = 1 行组标题（B=组代码，C:F 合并黄底写套装等级）+ N 行明细
 */
export interface TemplateMap {
  sheetName: string
  titleCell: string
  titlePrefix: string
  headerRow: number
  firstDataRow: number
  /** 表格固定结束行：数据区不足时补齐到该行，多余行留空但保持表格样式 */
  lastDataRow: number
  /** 组标题行样式样板行号 */
  groupSampleRow: number
  /** 明细行样式样板行号 */
  detailSampleRow: number
  /** 写值时涉及的列：B=序号 C=名称 D=型号 E=数量（E:F 合并，无 Remark 列） */
  columns: { no: number; name: number; model: number; qty: number; remark: number }
  /** 组标题中 C:F 合并的起止列 */
  groupTitleMerge: { from: number; to: number }
  /** 组处理顺序 */
  groupOrder: ('D' | 'C' | 'B' | 'A')[]
}

export const TEMPLATE_MAP: TemplateMap = {
  sheetName: 'Sheet1',
  titleCell: 'B5',
  titlePrefix: '项目配置清单',
  headerRow: 6,
  firstDataRow: 7,
  lastDataRow: 25,
  groupSampleRow: 7,
  detailSampleRow: 8,
  columns: { no: 2, name: 3, model: 4, qty: 5, remark: 6 },
  groupTitleMerge: { from: 3, to: 6 },
  groupOrder: ['D', 'C', 'B', 'A'],
}
