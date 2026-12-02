/** 正式模板（Book1.xlsx）分组清单的一行：B=序号 C=名称 D=型号 E=数量 F=备注 */
export interface ExportRow {
  /** C 列：名称（类别，如「主扩全频扬声器」） */
  name: string
  /** D 列：品牌 + 型号 */
  model: string
  /** E 列：数量（与 F 列合并，F 列不填内容） */
  qty: number
}

/** 一个分组：组代码 + 套装标题 + 明细 */
export interface ExportGroup {
  code: 'D' | 'C' | 'B' | 'A'
  title: string
  rows: ExportRow[]
}

export interface ExportData {
  sceneName: string
  date: string
  groups: ExportGroup[]
}
