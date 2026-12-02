export interface Scene {
  id: string
  name: string
  note: string
}

export interface Speaker {
  scene: string
  model: string
  level: string
  desc: string
  minQty: string
  drive: '有源' | '无源'
  powerW: number
  maxSpl: number
  impedance: number | '不适用'
  note: string
}

export interface Sub {
  fullRange: string
  model: string
  level: string
  kind: '超低' | '吸顶'
  desc: string
  bind: string
  drive: '有源' | '无源'
  powerW: number
  maxSpl: number
  impedance: number | '不适用'
  recommendQty: string
  qtyRule: string
  note: string
}

export interface Amplifier {
  model: string
  level: string
  channels: number
  ohm16: number | null
  ohm8: number
  ohm4: number
  ohm2: number
  bridge16: number | null
  bridge8: number
  bridge4: number
  note: string
  scope: '通用' | '商用套装'
  qtyMode: '自动试算' | '手动填写'
}

export interface RoutingItem {
  plan: string
  product: string
  desc: string
  qtyRule: string
  constraint: string
  note: string
  brand: string
  model: string
  brandConfirmed: boolean
  autoKind: 'outputCard' | 'bob2' | null
}

export interface EngineItem {
  set: string
  product: string
  desc: string
  qty: string
  note: string
  brand: string
  model: string
  brandConfirmed: boolean
}

export interface Rule {
  id: string
  step: string
  name: string
  type: string
  condition: string
  result: string
  status: string
  note: string
}

export interface Dataset {
  scenes: Scene[]
  speakers: Speaker[]
  subs: Sub[]
  amplifiers: Amplifier[]
  routing: RoutingItem[]
  engines: EngineItem[]
  rules: Rule[]
}

export interface AmpModeResult {
  singlePower: number
  singleOk: boolean
  singleQty: number
  bridgePower: number
  bridgeStatus: '满足' | '不足' | '禁止'
  bridgeQty: number
}

export interface AmpConclusion {
  model: string
  mode: '单通道' | '桥接' | '不可用'
  power: number | null
  perUnitChannels: number | null
  qty: number | null
  selectable: boolean
  reason: string
  detail: AmpModeResult
}
