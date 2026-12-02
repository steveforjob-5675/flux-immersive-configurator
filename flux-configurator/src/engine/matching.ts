import type {
  Dataset, Scene, Speaker, Sub, Amplifier, AmpModeResult, AmpConclusion, EngineItem,
} from '../types'

const parseQty = (text: string): number => {
  const m = String(text).match(/\d+/)
  return m ? parseInt(m[0], 10) : 0
}

/**
 * 商用配置判定（R23 / R24 / R25 / R26 共用口径）
 * 条件：场景 = 商用场景，或已选全频型号含 COL800。
 * 一旦成立，步骤③改称「吸顶」、功放固定绑定、所有数量手填、④⑤ 不互斥跳过。
 */
export function isCommercialConfig(scene: Scene | null, speakerModel: string | null): boolean {
  return scene?.id === 'SCENE-COMMERCIAL'
    || scene?.name === '商用场景'
    || !!speakerModel?.includes('COL800')
}

/** 商用配置固定绑定的功放（scope = 商用套装）：数量手填，不做自动试算 */
export function commercialAmplifier(data: Dataset): Amplifier | null {
  return data.amplifiers.find((a) => a.scope === '商用套装') ?? null
}

/** 演出市场参与自动试算的功放（排除商用套装） */
export function generalAmplifiers(data: Dataset): Amplifier[] {
  return data.amplifiers.filter((a) => a.scope !== '商用套装')
}

export function availableSpeakers(data: Dataset, sceneName: string | null): Speaker[] {
  if (!sceneName) return []
  return data.speakers.filter((s) => s.scene === sceneName)
}

/**
 * 按全频型号找强制绑定的超低 / 吸顶。
 * V5 新增「等级」列后，同名型号可对应不同等级与不同绑定（如 COL800 商用套装→Control 400、
 * 专业套装→8128），因此优先按「型号 + 等级」精确匹配，找不到再回退到仅按型号（兼容旧数据）。
 */
export function boundSub(data: Dataset, fullRangeModel: string | null, fullRangeLevel?: string): Sub | null {
  if (!fullRangeModel) return null
  const candidates = data.subs.filter((s) => s.fullRange === fullRangeModel)
  if (!candidates.length) return null
  if (fullRangeLevel) {
    const exact = candidates.find((s) => s.level === fullRangeLevel)
    if (exact) return exact
  }
  return candidates[0]
}

export function recommendSubQty(sub: Sub): number {
  return parseQty(sub.recommendQty)
}

export function minSpeakerQty(spk: Speaker): number {
  return parseQty(spk.minQty)
}

export interface AmpCalcInput {
  maxSinglePowerW: number
  passiveCount: number
  impedance: '16Ω' | '8Ω' | '4Ω' | '2Ω'
  margin: number
}

function modeResult(amp: Amplifier, input: AmpCalcInput, needPerChannel: number): AmpModeResult {
  const imp = input.impedance
  const singlePower =
    imp === '16Ω' ? (amp.ohm16 ?? 0) :
    imp === '8Ω' ? amp.ohm8 :
    imp === '4Ω' ? amp.ohm4 : amp.ohm2

  const bridgePower =
    imp === '2Ω' ? 0 :
    imp === '16Ω' ? (amp.bridge16 ?? 0) :
    imp === '8Ω' ? amp.bridge8 : amp.bridge4

  const singleQty = Math.ceil(input.passiveCount / amp.channels)
  const bridgeQty = Math.ceil(input.passiveCount / 2)

  const bridgeStatus: AmpModeResult['bridgeStatus'] =
    imp === '2Ω' ? '禁止' : bridgePower >= needPerChannel ? '满足' : '不足'

  return {
    singlePower,
    singleOk: singlePower >= needPerChannel,
    singleQty,
    bridgePower,
    bridgeStatus,
    bridgeQty,
  }
}

export function evaluateAmplifiers(amps: Amplifier[], input: AmpCalcInput): AmpConclusion[] {
  const needPerChannel = input.maxSinglePowerW * input.margin

  return amps.map((amp) => {
    const detail = modeResult(amp, input, needPerChannel)
    let mode: AmpConclusion['mode']
    let reason: string

    if (detail.singleOk) {
      mode = '单通道'
      reason = '单通道功率已够，优先选（台数少、成本低）'
    } else if (detail.bridgeStatus === '满足') {
      mode = '桥接'
      reason = '单通道不够、桥接满足（台数翻倍）'
    } else if (input.impedance === '2Ω') {
      mode = '不可用'
      reason = '2Ω 禁止桥接，且单通道功率不足'
    } else {
      mode = '不可用'
      reason = '单通道与桥接均不满足，不推荐'
    }

    const selectable = mode !== '不可用'
    return {
      model: amp.model,
      mode,
      power: selectable
        ? mode === '单通道' ? detail.singlePower : detail.bridgePower
        : null,
      perUnitChannels: selectable ? (mode === '单通道' ? amp.channels : 2) : null,
      qty: selectable
        ? mode === '单通道' ? detail.singleQty : detail.bridgeQty
        : null,
      selectable,
      reason,
      detail,
    }
  })
}

export interface RoutingPlan {
  plan: string
  lines: { product: string; desc: string; qty: string; constraint: string; note: string }[]
  available: boolean
  reason: string
}

/**
 * R15（2026-12-01 第三轮修订，已确认）：
 * - 商用配置（商用场景 或 全频含 COL800）：方案一 / 方案二恒可选，豁免 16 只上限；
 * - 其余情况：方案二沿用 16 通道上限，扬声器总数（含超低 / 吸顶）> 16 时不可选。
 * 原「所有场景恒可选」口径已作废。
 */
export function routePlans(data: Dataset, speakerCount: number, commercial = false): RoutingPlan[] {
  const grouped = new Map<string, RoutingPlan>()
  for (const item of data.routing) {
    if (!grouped.has(item.plan)) {
      grouped.set(item.plan, { plan: item.plan, lines: [], available: true, reason: '' })
    }
    grouped.get(item.plan)!.lines.push({
      product: item.product,
      desc: item.desc,
      qty: item.qtyRule,
      constraint: item.constraint,
      note: item.note,
    })
  }

  const plans = Array.from(grouped.values())
  for (const plan of plans) {
    if (plan.plan.includes('方案二')) {
      if (commercial) {
        plan.available = true
        plan.reason = `商用配置：两个路由套装均可选，豁免 16 只上限（当前扬声器 ${speakerCount} 只）`
      } else {
        const ok = speakerCount <= 16
        plan.available = ok
        plan.reason = ok
          ? `扬声器总数 ${speakerCount} ≤ 16，可选`
          : `扬声器总数 ${speakerCount} > 16，超出 16 通道上限，不可选`
      }
    } else {
      plan.available = true
      plan.reason = commercial
        ? '商用配置：所有设备数量手动填写，不做自动计算'
        : '输出卡最多 3 张（12 通道），不足部分用 BOB2 扩展'
    }
  }
  return plans
}

export function engineSets(data: Dataset) {
  const grouped = new Map<string, EngineItem[]>()
  for (const item of data.engines) {
    if (!grouped.has(item.set)) grouped.set(item.set, [])
    grouped.get(item.set)!.push(item)
  }
  return Array.from(grouped.entries()).map(([set, items]) => ({ set, items }))
}

export interface AutoQtyResult {
  outputCards: number
  bob2: number
  outputCardChannels: number
  gap: number
}

/**
 * 方案一输出卡与 BOB2 自动数量（仅演出市场调用；R25：商用市场不做自动计算）
 * - 每张输出卡 4 通道，接 4 只扬声器
 * - 输入卡固定 1 张，输出卡 + 输入卡 ≤ 4 张 → 输出卡最多 3 张
 * - 输出卡通道不足时，BOB2 补充，每台 8 通道，无数量上限
 */
export function autoRoutingQty(speakerCount: number): AutoQtyResult {
  const maxOutputCards = 3
  const outputCards = Math.min(Math.ceil(speakerCount / 4), maxOutputCards)
  const outputCardChannels = outputCards * 4
  const gap = Math.max(0, speakerCount - outputCardChannels)
  const bob2 = gap > 0 ? Math.ceil(gap / 8) : 0
  return { outputCards, bob2, outputCardChannels, gap }
}
