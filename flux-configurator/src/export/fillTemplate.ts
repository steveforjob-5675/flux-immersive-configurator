import ExcelJS from 'exceljs'
import { EXPORT_TEMPLATE_BASE64 } from '../data/exportTemplate'
import type { ExportData, ExportGroup, ExportRow } from './types'
import { TEMPLATE_MAP as M } from './templateMap'

const base64ToArrayBuffer = (b64: string): ArrayBuffer => {
  const binary = atob(b64)
  const bytes = new Uint8Array(binary.length)
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i)
  return bytes.buffer
}

/** 单元格样式快照（含样式对象深拷贝） */
type CellStyles = (Record<string, unknown> | null)[]
const snapshotStyles = (row: ExcelJS.Row, cols: number[]): CellStyles =>
  cols.map((c) => {
    const cell = row.getCell(c)
    return cell.style ? JSON.parse(JSON.stringify(cell.style)) : null
  })
const applyStyles = (row: ExcelJS.Row, cols: number[], styles: CellStyles) => {
  cols.forEach((c, i) => {
    const s = styles[i]
    if (s) row.getCell(c).style = s as ExcelJS.Cell['style']
  })
}

/** 合并后给从单元格补回主单元格样式：ExcelJS 默认清空合并区非主格样式，会露出白底 */
const fillMergedStyle = (sheet: ExcelJS.Worksheet, rowNo: number, fromCol: number, toCol: number) => {
  const master = sheet.getRow(rowNo).getCell(fromCol).style
  for (let c = fromCol + 1; c <= toCol; c++) {
    sheet.getRow(rowNo).getCell(c).style = JSON.parse(JSON.stringify(master)) as ExcelJS.Cell['style']
  }
}

/** 表格左右两侧装饰列（A/G）：模板自带米色底，需延续到固定结束行 */
const EDGE_COLS = [1, 7]

/** 取消数据区内所有旧的合并（保留表头以上区域） */
const clearMergesInDataArea = (sheet: ExcelJS.Worksheet, fromRow: number) => {
  const merges = [...(sheet.model.merges ?? [])]
  for (const range of merges) {
    const first = parseInt(range.split(':')[0].replace(/\D/g, ''), 10)
    if (first >= fromRow) sheet.unMergeCells(range)
  }
}

/** 清空数据区所有旧值与样式，避免样例残留 */
const clearDataArea = (sheet: ExcelJS.Worksheet, fromRow: number, toRow: number, cols: number[]) => {
  for (let r = fromRow; r <= toRow; r++) {
    const row = sheet.getRow(r)
    for (const c of cols) {
      const cell = row.getCell(c)
      cell.value = null
      cell.style = {}
    }
  }
}

/** 写组标题行：B=组代码，C=套装名（C:F 合并黄底） */
const writeGroupTitle = (sheet: ExcelJS.Worksheet, rowNo: number, group: ExportGroup, styles: CellStyles) => {
  const row = sheet.getRow(rowNo)
  const { no, name } = M.columns
  const { from, to } = M.groupTitleMerge
  row.getCell(no).value = group.code
  row.getCell(name).value = group.title
  applyStyles(row, [no, from, from + 1, from + 2, to], styles)
  sheet.mergeCells(rowNo, from, rowNo, to)
  // 合并后重新写主单元格，防止值被合并过程清空；并给合并区补色，不露白格
  sheet.getRow(rowNo).getCell(name).value = group.title
  fillMergedStyle(sheet, rowNo, from, to)
}

/** 写明细行：B=序号 C=名称 D=型号 E:F 合并为数量（无 Remark 列，整行沿用产品单元格米色） */
const writeDetail = (sheet: ExcelJS.Worksheet, rowNo: number, seq: number, item: ExportRow, styles: CellStyles) => {
  const row = sheet.getRow(rowNo)
  const { no, name, model, qty, remark } = M.columns
  row.getCell(no).value = seq
  row.getCell(name).value = item.name
  row.getCell(model).value = item.model
  // 先给 E、F 都套产品行样式，再合并，保证合并区整体与产品单元格同色
  applyStyles(row, [no, name, model, qty, remark], styles)
  row.getCell(qty).value = item.qty
  row.getCell(remark).value = null
  sheet.mergeCells(rowNo, qty, rowNo, remark)
  sheet.getRow(rowNo).getCell(qty).value = item.qty
  fillMergedStyle(sheet, rowNo, qty, remark)
}

/** 写空白明细行：B~D 留空、E:F 合并为数量区，沿用产品行样式与边框（内容留空） */
const writeBlankDetail = (sheet: ExcelJS.Worksheet, rowNo: number, styles: CellStyles) => {
  const row = sheet.getRow(rowNo)
  const { no, name, model, qty, remark } = M.columns
  applyStyles(row, [no, name, model, qty, remark], styles)
  for (const c of [no, name, model, qty, remark]) row.getCell(c).value = null
  sheet.mergeCells(rowNo, qty, rowNo, remark)
  fillMergedStyle(sheet, rowNo, qty, remark)
}

/** 加载正式模板、按组填充清单、返回 xlsx Blob */
export async function fillTemplate(data: ExportData): Promise<Blob> {
  const wb = new ExcelJS.Workbook()
  await wb.xlsx.load(base64ToArrayBuffer(EXPORT_TEMPLATE_BASE64))
  const sheet = wb.getWorksheet(M.sheetName) ?? wb.worksheets[0]
  if (!sheet) throw new Error('模板缺少工作表：' + M.sheetName)

  const cols = [M.columns.no, M.columns.name, M.columns.model, M.columns.qty, M.columns.remark]
  const groupStyles = snapshotStyles(sheet.getRow(M.groupSampleRow), cols)
  const detailStyles = snapshotStyles(sheet.getRow(M.detailSampleRow), cols)
  // A/G 边缘列样式快照（取模板明细样板行），用于延续到底部空白行
  const edgeStyles = snapshotStyles(sheet.getRow(M.detailSampleRow), EDGE_COLS)

  const groups = M.groupOrder
    .map((code) => data.groups.find((g) => g.code === code))
    .filter((g): g is ExportGroup => !!g && g.rows.length > 0)
  const needed = groups.reduce((n, g) => n + 1 + g.rows.length, 0)

  const oldLast = sheet.rowCount
  // 表格固定到第 25 行：内容不足时多余行留空；若内容本身超过 25 行则按实际行数延伸
  const endRow = Math.max(M.lastDataRow, M.firstDataRow + needed - 1)
  // 行数不足时补足（新增的行稍后统一套用样板样式）
  while (sheet.rowCount < endRow) sheet.insertRow(sheet.rowCount + 1, [])

  clearMergesInDataArea(sheet, M.firstDataRow)
  clearDataArea(sheet, M.firstDataRow, Math.max(oldLast, sheet.rowCount), cols)
  // A/G 边缘列：模板第 7~18 行已有米色底，但其后的新增行需补上，保证整表填充到第 25 行
  for (let rr = M.firstDataRow; rr <= endRow; rr++) applyStyles(sheet.getRow(rr), EDGE_COLS, edgeStyles)

  // 表头：E:F 合并为 QTY，取消 Remark 栏
  const header = sheet.getRow(M.headerRow)
  header.getCell(M.columns.remark).value = null
  sheet.mergeCells(M.headerRow, M.columns.qty, M.headerRow, M.columns.remark)
  header.getCell(M.columns.qty).value = 'QTY'
  fillMergedStyle(sheet, M.headerRow, M.columns.qty, M.columns.remark)

  let r = M.firstDataRow
  for (const group of groups) {
    writeGroupTitle(sheet, r++, group, groupStyles)
    group.rows.forEach((item, i) => writeDetail(sheet, r++, i + 1, item, detailStyles))
  }
  // 第 7 行到第 25 行的空余行：保留明细行样式与 E:F 合并，内容留空
  for (; r <= endRow; r++) writeBlankDetail(sheet, r, detailStyles)

  // 标题：项目配置清单 · <场景>；清掉图片上重复的 Model/QTY/Remark 表头
  const title = M.titlePrefix + (data.sceneName ? ` · ${data.sceneName}` : '')
  sheet.getCell(M.titleCell).value = title
  for (const c of [M.columns.model, M.columns.qty, M.columns.remark]) sheet.getRow(5).getCell(c).value = null

  const buffer = await wb.xlsx.writeBuffer()
  return new Blob([buffer as BlobPart], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  })
}
