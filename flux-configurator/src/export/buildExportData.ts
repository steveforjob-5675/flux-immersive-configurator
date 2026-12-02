import type { ExportData, ExportGroup, ExportRow } from './types'
import { tierOf, routeTierOf, engineMetalOf } from './tier'

const KNOWN_BRANDS = ['JBL', 'Crown', 'BSS', 'SoundCraft', 'FLUX']

/** 从「JBL VRX932-LA」这类文本拆出品牌与型号；已带独立 brand 的项直接传入即可 */
const splitBrand = (text: string): { brand: string; model: string } => {
  for (const b of KNOWN_BRANDS) {
    if (text.startsWith(`${b} `)) return { brand: b, model: text.slice(b.length + 1) }
  }
  return { brand: '', model: text }
}

export interface ItemLike {
  brand: string
  model: string
  desc: string
  qty: number
}

export interface ExportInput {
  sceneName: string
  commercial: boolean
  speaker: (ItemLike & { level: string }) | null
  bound: (ItemLike & { level: string }) | null
  amp: { model: string; level: string; qty: number; mode?: string } | null
  route: { plan: string; items: ItemLike[] } | null
  engine: { set: string; items: ItemLike[] } | null
}

/** 等级原文 → 模板组标题用的套装名，如「旗舰套装」 */
const suiteTitle = (level: string): string => {
  const t = tierOf(level)?.label ?? ''
  return t ? `${t}套装` : ''
}

/** 把六步选择状态转成模板的四组清单；数量由 App 侧解析后传入，口径与页面显示一致 */
export function buildExportData(input: ExportInput): ExportData {
  const row = (name: string, brand: string, model: string, qty: number): ExportRow => ({
    name, model: brand ? `${brand} ${model}` : model, qty,
  })
  const add = (item: ItemLike, fallbackName: string) => {
    const b = item.brand ? { brand: item.brand, model: item.model } : splitBrand(item.model)
    return row(item.desc || fallbackName, b.brand, b.model, item.qty)
  }

  const groups: ExportGroup[] = []

  // D 组：扬声器（主扩全频 + 绑定超低/吸顶），标题取全频等级
  const dRows: ExportRow[] = []
  if (input.speaker) dRows.push(add(input.speaker, '主扩全频扬声器'))
  if (input.bound) dRows.push(add(input.bound, input.commercial ? '吸顶扬声器' : '超低频扬声器'))
  if (dRows.length) groups.push({ code: 'D', title: suiteTitle(input.speaker?.level ?? ''), rows: dRows })

  // C 组：功率放大器（新增组）
  if (input.amp) {
    const b = splitBrand(input.amp.model)
    groups.push({
      code: 'C',
      title: suiteTitle(input.amp.level),
      rows: [row('功率放大器', b.brand, b.model, input.amp.qty)],
    })
  }

  // B 组：信号路由（方案一/方案二）
  if (input.route && input.route.items.length) {
    groups.push({
      code: 'B',
      title: `${routeTierOf(input.route.plan)?.label ?? ''}套装`,
      rows: input.route.items.map((i) => add(i, '路由设备')),
    })
  }

  // A 组：沉浸声核心引擎
  if (input.engine && input.engine.items.length) {
    const metal = engineMetalOf(input.engine.set)
    groups.push({
      code: 'A',
      title: metal === 'gold' ? '旗舰套装' : metal === 'silver' ? '专业套装' : '',
      rows: input.engine.items.map((i) => add(i, '沉浸声引擎设备')),
    })
  }

  const d = new Date()
  const date = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`
  return { sceneName: input.sceneName, date, groups }
}
