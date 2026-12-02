import type { TierBadge } from '../components/SelectionCard'

/** V5 等级原文归一为三档：旗舰（金）/ 专业（银）/ 商用（铜） */
export const tierOf = (level?: string): TierBadge | undefined => {
  if (!level) return undefined
  if (level.includes('旗舰')) return { label: '旗舰', tone: 'gold' }
  if (level.includes('专业')) return { label: '专业', tone: 'silver' }
  if (level.includes('商用')) return { label: '商用', tone: 'copper' }
  return undefined
}

/** 路由表无等级栏：按用户指定，方案一为旗舰、方案二为专业 */
export const routeTierOf = (plan: string): TierBadge | undefined =>
  plan.includes('方案一') ? { label: '旗舰', tone: 'gold' } : { label: '专业', tone: 'silver' }

/** 引擎套装无等级栏，按套装名称整卡套金属色（引擎卡不带徽章） */
export const engineMetalOf = (set: string): 'gold' | 'silver' | undefined =>
  set.includes('旗舰') ? 'gold' : set.includes('专业') ? 'silver' : undefined

/** 导出用：等级中文标签，无等级返回空串 */
export const tierLabel = (level?: string): string => tierOf(level)?.label ?? ''
