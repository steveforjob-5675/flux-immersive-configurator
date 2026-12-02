import { useEffect, useMemo, useState } from 'react'
import dataset from './data/dataset.json'
import type { Dataset, Scene, Speaker, Sub, RoutingItem } from './types'
import {
  availableSpeakers, boundSub, recommendSubQty, minSpeakerQty,
  evaluateAmplifiers, routePlans, engineSets, autoRoutingQty,
  isCommercialConfig, commercialAmplifier, generalAmplifiers,
} from './engine/matching'
import type { AmpCalcInput } from './engine/matching'
import StepShell from './components/StepShell'
import SelectionCard from './components/SelectionCard'
import ItemTable from './components/ItemTable'
import QtyStepper from './components/QtyStepper'
import { tierOf, routeTierOf, engineMetalOf } from './export/tier'
import { buildExportData } from './export/buildExportData'
import { fillTemplate } from './export/fillTemplate'
import { SCENE_CARD_VISUALS } from './config/sceneCards'
import { SCENE_IMAGES } from './data/sceneImages'

const data = dataset as Dataset

const STEP_LABELS = ['场景', '全频', '超低', '功放', '路由', '引擎']

type AmpChoice = { model: string; mode: string; qty: number; reason: string } | null

export default function App() {
  // 选择状态
  const [scene, setScene] = useState<Scene | null>(null)
  const [speaker, setSpeaker] = useState<Speaker | null>(null)
  const [speakerQty, setSpeakerQty] = useState<number>(0)
  const [sub, setSub] = useState<Sub | null>(null)
  const [subQty, setSubQty] = useState<number>(0)
  const [margin, setMargin] = useState<number>(1.5)
  const [ampChoice, setAmpChoice] = useState<AmpChoice>(null)
  // R24：商用配置固定绑定功放，台数由用户手填（不做自动试算）
  const [ampQty, setAmpQty] = useState<number>(1)
  const [routePlan, setRoutePlan] = useState<string | null>(null)
  const [engine, setEngine] = useState<string | null>(null)
  // 数量手动覆盖：key = "作用域::型号"，值为用户修改后的数量；未覆盖则用自动/默认值
  const [qtyOverrides, setQtyOverrides] = useState<Record<string, number>>({})
  // 手机端：配单清单抽屉展开状态
  const [summaryOpen, setSummaryOpen] = useState(false)
  // Excel 导出状态
  const [exporting, setExporting] = useState(false)
  const [exported, setExported] = useState(false)

  const setQty = (key: string, v: number) => setQtyOverrides((prev) => ({ ...prev, [key]: v }))
  const resetQty = (key: string) => setQtyOverrides((prev) => {
    const next = { ...prev }; delete next[key]; return next
  })
  const getQty = (key: string, fallback: number) => qtyOverrides[key] ?? fallback

  // V5 占位数量（「？ 只起」「待定」）会被解析为 0。商用市场虽然全部数量手填，
  // 但仍需给一个可用默认值，否则全频 / 强制绑定的吸顶喇叭不会进入配单清单、流程卡在前一步。
  // 演出市场沿用原有最小数量与推荐数量，不做改动。
  const speakerQtyOf = (s: Speaker): number => {
    const n = minSpeakerQty(s)
    return isCommercialConfig(scene, s.model) && n === 0 ? 1 : n
  }
  const bindQtyOf = (model: string, b: Sub | null): number => {
    if (!b) return 0
    const n = recommendSubQty(b)
    return isCommercialConfig(scene, model) && n === 0 ? 1 : n
  }

  const speakers = useMemo(() => availableSpeakers(data, scene?.name ?? null), [scene])
  // 传入等级消歧：同名 COL800 在「商用套装 / 专业套装」下绑定不同喇叭
  const bound = useMemo(() => boundSub(data, speaker?.model ?? null, speaker?.level), [speaker])

  // R23/R24/R25/R26 共用的商用配置判定；成立时步骤③改称「吸顶」
  const commercial = isCommercialConfig(scene, speaker?.model ?? null)
  const bindLabel = commercial ? '吸顶扬声器' : '超低频扬声器'
  const stepLabels = [...STEP_LABELS]
  if (commercial) stepLabels[2] = '吸顶'
  const commercialAmp = useMemo(() => commercialAmplifier(data), [])
  const generalAmps = useMemo(() => generalAmplifiers(data), [])

  const hasPassive = speaker?.drive === '无源' || sub?.drive === '无源'
  const hasActive = speaker?.drive === '有源' || sub?.drive === '有源'

  const passiveSpeakers = [speaker, sub].filter((s): s is Speaker | Sub => !!s && s.drive === '无源')
  const maxSinglePower = passiveSpeakers.length ? Math.max(...passiveSpeakers.map((s) => s.powerW)) : 0
  const passiveCount = passiveSpeakers.reduce((sum, s) => {
    if (s === speaker) return sum + speakerQty
    if (s === sub) return sum + subQty
    return sum
  }, 0)

  const impValue: AmpCalcInput['impedance'] = (() => {
    const imp = passiveSpeakers.find((s) => s.impedance !== '不适用')?.impedance
    if (imp === 16 || imp === 8 || imp === 4 || imp === 2) return `${imp}Ω`
    return '8Ω'
  })()

  const ampInput: AmpCalcInput = {
    maxSinglePowerW: maxSinglePower,
    passiveCount,
    impedance: impValue,
    margin,
  }
  // R24：商用配置不走功率/台数自动试算；演出市场只在「通用」功放里试算
  const ampResults = useMemo(
    () => commercial ? [] : evaluateAmplifiers(generalAmps, ampInput),
    [commercial, generalAmps, maxSinglePower, passiveCount, impValue, margin],
  )

  const totalSpeakers = speakerQty + subQty
  // R15（第三轮修订）：仅商用配置两套装恒可选；其余情况方案二受扬声器总数 16 只上限
  const plans = useMemo(() => routePlans(data, totalSpeakers, commercial), [totalSpeakers, commercial])
  const plan2Available = plans.find((p) => p.plan.includes('方案二'))?.available ?? true
  // 数量变化导致已选方案变为不可选时清空选择，避免配单清单残留失效方案
  useEffect(() => {
    if (routePlan && plans.some((p) => p.plan === routePlan && !p.available)) setRoutePlan(null)
  }, [plans, routePlan])
  const engines = useMemo(() => engineSets(data), [])
  // R25：autoQty 只供演出市场使用，商用市场全部数量手填
  const autoQty = useMemo(() => autoRoutingQty(totalSpeakers), [totalSpeakers])

  const routingFallback = (r: RoutingItem): number => {
    if (commercial) return r.autoKind === 'bob2' ? 0 : 1
    if (r.autoKind === 'outputCard') return autoQty.outputCards
    if (r.autoKind === 'bob2') return autoQty.bob2
    return parseInt(r.qtyRule) || 1
  }
  const routingAutoValue = (r: RoutingItem): number | undefined => {
    if (commercial) return undefined
    if (r.autoKind === 'outputCard') return autoQty.outputCards
    if (r.autoKind === 'bob2') return autoQty.bob2
    return undefined
  }

  // 步骤完成判定
  const speakerChosen = !!speaker && subQty >= 0 && !!sub
  const done = [
    !!scene,
    !!speaker && speakerQty > 0,
    !!sub && subQty > 0,
    // R26：商用配置下 ④功放 与 ⑤路由 都必须显示，不再互斥跳过
    !speakerChosen ? false : commercial ? (!!commercialAmp && ampQty > 0) : hasPassive ? !!ampChoice : true,
    !speakerChosen ? false : commercial ? !!routePlan : hasActive ? !!routePlan : true,
    !!engine,
  ]
  const skipped = [
    false, false, false,
    speakerChosen && !commercial && !hasPassive,
    speakerChosen && !commercial && !hasActive,
    false,
  ]
  const activeStep = done.findIndex((d, i) => !d && !skipped[i])
  // 进度：完成或跳过的步骤都计入
  const completedCount = done.filter((d, i) => d || skipped[i]).length
  const progressPct = Math.round((completedCount / stepLabels.length) * 100)
  const currentStepNo = activeStep < 0 ? stepLabels.length : activeStep + 1
  const progressLabel = activeStep < 0 ? '配单完成' : `第 ${currentStepNo} 步 / 共 ${stepLabels.length} 步`
  const progressCurrent = activeStep < 0 ? '全部完成' : stepLabels[activeStep]

  const jumpTo = (target: number) => {
    // 回退时清除后续选择；步骤③是强制绑定项，单独回到③时保留绑定型号与数量
    if (target <= 0) { setScene(null); setSpeaker(null); setSpeakerQty(0); setSub(null); setSubQty(0); setAmpChoice(null); setRoutePlan(null); setEngine(null) }
    if (target <= 1) { setSpeaker(null); setSpeakerQty(0); setSub(null); setSubQty(0); setAmpChoice(null); setRoutePlan(null); setEngine(null) }
    if (target === 2 && speaker) {
      const b = boundSub(data, speaker.model, speaker.level)
      setSub(b); setSubQty(bindQtyOf(speaker.model, b))
    }
    if (target <= 2) { setAmpQty(1); setQtyOverrides({}); setAmpChoice(null); setRoutePlan(null); setEngine(null) }
    if (target <= 3) { setAmpChoice(null); setRoutePlan(null); setEngine(null) }
    if (target <= 4) { setRoutePlan(null); setEngine(null) }
    if (target <= 5) { setEngine(null) }
  }

  const selectScene = (s: Scene) => {
    setScene(s); setSpeaker(null); setSpeakerQty(0); setSub(null); setSubQty(0)
    setAmpChoice(null); setAmpQty(1); setRoutePlan(null); setEngine(null); setQtyOverrides({})
  }
  const selectSpeaker = (s: Speaker) => {
    setSpeaker(s); setSpeakerQty(speakerQtyOf(s))
    // ③ 仍与全频强制绑定：自动带出唯一型号并置为已选（保持原有自动绑定口径）
    const b = boundSub(data, s.model, s.level); setSub(b); setSubQty(bindQtyOf(s.model, b))
    setAmpChoice(null); setAmpQty(1); setRoutePlan(null); setEngine(null); setQtyOverrides({})
  }

  const qtyOf = (scope: string, model: string, fallback: number) => getQty(`${scope}::${model}`, fallback)
  const routeSummary: { brandModel: string; qty: number }[] = []
  if (routePlan) {
    for (const r of data.routing.filter((x) => x.plan === routePlan)) {
      const qty = qtyOf(routePlan, r.model, routingFallback(r))
      if (qty > 0) routeSummary.push({ brandModel: `${r.brand} ${r.model}`, qty })
    }
  }
  const engineSummary: { brandModel: string; qty: number }[] = []
  if (engine) {
    for (const i of data.engines.filter((x) => x.set === engine)) {
      const parsed = parseInt(i.qty) || 1
      const qty = commercial ? qtyOf(engine, i.model, parsed) : parsed
      if (qty > 0) engineSummary.push({ brandModel: `${i.brand} ${i.model}`, qty })
    }
  }

  const summary = [
    scene && { label: '应用场景', value: scene.name },
    speaker && { label: '主扩全频', value: `${speaker.model} × ${speakerQty}` },
    sub && { label: commercial ? '吸顶扬声器' : '超低频', value: `${sub.model} × ${subQty}` },
    commercial
      ? commercialAmp && { label: '功率放大器', value: `${commercialAmp.model} × ${ampQty}（手动填写）` }
      : ampChoice && { label: '功率放大器', value: `${ampChoice.model} × ${ampChoice.qty}（${ampChoice.mode}）` },
  ].filter(Boolean) as { label: string; value: string }[]
  const configCount = summary.length + routeSummary.length + engineSummary.length + (routePlan ? 1 : 0) + (engine ? 1 : 0)

  // 导出 Excel：数量口径复用上面的 routeSummary / engineSummary，与页面显示一致
  const handleExport = async () => {
    if (configCount === 0 || exporting) return
    setExporting(true); setExported(false)
    try {
      // 与页面配单清单同口径：数量为 0 的选配设备不进导出
      const routeItems = routePlan
        ? data.routing.filter((r) => r.plan === routePlan).map((r) => ({
            brand: r.brand, model: r.model, desc: r.desc,
            qty: qtyOf(routePlan, r.model, routingFallback(r)),
          })).filter((r) => r.qty > 0)
        : []
      const engineItems = engine
        ? data.engines.filter((i) => i.set === engine).map((i) => {
            const parsed = parseInt(i.qty) || 1
            return {
              brand: i.brand, model: i.model, desc: i.desc,
              qty: commercial ? qtyOf(engine, i.model, parsed) : parsed,
            }
          }).filter((i) => i.qty > 0)
        : []
      const ampModel = commercial ? commercialAmp?.model : ampChoice?.model
      const exportData = buildExportData({
        sceneName: scene?.name ?? '',
        commercial,
        speaker: speaker ? { brand: '', model: speaker.model, desc: speaker.desc, qty: speakerQty, level: speaker.level } : null,
        bound: sub ? { brand: '', model: sub.model, desc: sub.desc, qty: subQty, level: sub.level } : null,
        amp: ampModel ? { model: ampModel, level: generalAmps.concat(commercialAmp ? [commercialAmp] : []).find((a) => a.model === ampModel)?.level ?? '', qty: commercial ? ampQty : ampChoice?.qty ?? 0, mode: ampChoice?.mode } : null,
        route: routePlan ? { plan: routePlan, items: routeItems } : null,
        engine: engine ? { set: engine, items: engineItems } : null,
      })
      const blob = await fillTemplate(exportData)
      const url = URL.createObjectURL(blob)
      const a = document.createElement('a')
      a.href = url
      a.download = `FLUX配单清单_${scene?.name ?? '配单'}_${exportData.date}.xlsx`
      document.body.appendChild(a); a.click(); a.remove()
      URL.revokeObjectURL(url)
      setExported(true)
      setTimeout(() => setExported(false), 3000)
    } catch (err) {
      window.alert('导出失败：' + (err instanceof Error ? err.message : String(err)))
    } finally {
      setExporting(false)
    }
  }

  // 配单清单内容：桌面侧栏与手机抽屉共用
  const summaryCard = (
    <div className="summary-card">
      <h3>配单清单</h3>
      {configCount === 0 && <p className="empty">尚未选择任何设备</p>}
      {summary.map((s, i) => (
        <div className="summary-row" key={i}>
          <span className="summary-label">{s.label}</span>
          <span className="summary-value">{s.value}</span>
        </div>
      ))}
      {routePlan && (
        <div className="summary-group">
          <div className="summary-group-title">信号路由 · {routePlan}</div>
          {routeSummary.map((r, i) => (
            <div className="summary-line" key={i}><span>{r.brandModel}</span><b>× {r.qty}</b></div>
          ))}
        </div>
      )}
      {engine && (
        <div className="summary-group">
          <div className="summary-group-title">沉浸声引擎 · {engine}</div>
          {engineSummary.map((r, i) => (
            <div className="summary-line" key={i}><span>{r.brandModel}</span><b>× {r.qty}</b></div>
          ))}
        </div>
      )}
      <div className="summary-total">共 {configCount} 项配置</div>
      <button className="export-btn" disabled={configCount === 0 || exporting} onClick={handleExport}>
        {exported ? '已导出配单清单' : exporting ? '正在生成…' : '导出配单清单（Excel）'}
      </button>
    </div>
  )

  return (
    <div className="app">
      <header className="topbar">
        <div className="brand">
          <span className="brand-mark">FLUX</span>
          <div>
            <h1>沉浸声系统智能配单</h1>
          </div>
        </div>
      </header>

      <div className="progress-strip">
        <div className="progress-meta">
          <span className="progress-label">{progressLabel}</span>
          <span className="progress-current">{progressCurrent}</span>
        </div>
        <div className="progress-track"><div className="progress-fill" style={{ width: `${progressPct}%` }} /></div>
      </div>

      <nav className="stepper">
        {stepLabels.map((label, i) => (
          <button
            key={label}
            className={`stepper-item ${i === activeStep ? 'current' : ''} ${done[i] ? 'complete' : ''} ${skipped[i] ? 'skipped' : ''}`}
            onClick={() => done[i] && jumpTo(i)}
            disabled={!done[i]}
          >
            <span className="stepper-dot">{skipped[i] ? '—' : done[i] ? '✓' : i + 1}</span>
            <span>{label}</span>
            {skipped[i] && <small>跳过</small>}
          </button>
        ))}
      </nav>

      <div className="layout">
        <main className="main-col">
          {/* ① 场景 */}
          <StepShell index={1} title="选择应用场景" subtitle={`系统支持以下 ${data.scenes.length} 种场景`} active={activeStep === 0} done={done[0]} onJump={() => jumpTo(0)}>
            <div className="card-grid scene-grid">
              {data.scenes.map((s) => {
                const visual = SCENE_CARD_VISUALS[s.id]
                const image = visual ? SCENE_IMAGES[visual.imageKey] : undefined
                return (
                  <SelectionCard
                    key={s.id}
                    title={s.name}
                    subtitle={visual?.desc ?? s.note ?? undefined}
                    tags={visual?.tags}
                    media={image ? { src: image, alt: visual.caption, caption: visual.caption } : undefined}
                    selected={scene?.id === s.id}
                    onClick={() => selectScene(s)}
                  />
                )
              })}
            </div>
          </StepShell>

          {/* ② 全频 */}
          <StepShell index={2} title="选择主扩全频扬声器" subtitle={scene ? `根据「${scene.name}」匹配可选型号` : '请先选择场景'} active={activeStep === 1} done={done[1]} onJump={() => jumpTo(1)}>
            {scene ? (
              <>
                <div className="card-grid">
                  {speakers.map((s) => (
                    <SelectionCard
                      key={`${s.scene}::${s.model}`}
                      title={s.model}
                      subtitle={s.desc || undefined}
                      badge={tierOf(s.level)}
                      tags={[
                        ...(minSpeakerQty(s) > 0 ? [{ label: '建议最小数量', value: s.minQty }] : []),
                        { label: '功率', value: `${s.powerW}W` },
                        { label: '最大声压级', value: `${s.maxSpl}dB` },
                      ]}
                      selected={speaker?.model === s.model}
                      onClick={() => selectSpeaker(s)}
                    />
                  ))}
                </div>
                {speaker && (
                  <div className="qty-row">
                    <label>配置数量</label>
                    <QtyStepper value={speakerQty} min={minSpeakerQty(speaker)} onChange={setSpeakerQty} />
                    <span className="qty-hint">
                      {commercial ? '商用市场：数量请手动填写' : `建议最小 ${minSpeakerQty(speaker)} 只`}
                    </span>
                  </div>
                )}
              </>
            ) : <p className="empty">请先选择场景</p>}
          </StepShell>

          {/* ③ 超低 */}
          <StepShell
            index={3}
            title={`匹配${bindLabel}`}
            subtitle={speaker ? (commercial ? '数量请手动填写' : '数量可自定') : '请先选择全频扬声器'}
            active={activeStep === 2}
            done={done[2]}
            onJump={() => jumpTo(2)}
          >
            {bound ? (
              <>
                <div className="card-grid">
                  <SelectionCard
                    title={bound.model}
                    subtitle={bound.desc || undefined}
                    badge={tierOf(bound.level)}
                    tags={[
                      ...(recommendSubQty(bound) > 0 ? [{ label: '推荐数量', value: bound.recommendQty }] : []),
                      { label: '功率', value: `${bound.powerW}W` },
                      { label: '最大声压级', value: `${bound.maxSpl}dB` },
                    ]}
                    selected
                    onClick={() => {}}
                  />
                </div>
                <div className="qty-row">
                  <label>配置数量</label>
                  <QtyStepper
                    value={subQty}
                    min={0}
                    onChange={setSubQty}
                    recommend={commercial ? undefined : recommendSubQty(bound)}
                  />
                  <span className="qty-hint">
                    {commercial ? `${bindLabel}数量请手动填写` : `推荐 ${recommendSubQty(bound)} 只，可随意填写`}
                  </span>
                </div>
              </>
            ) : <p className="empty">请先选择全频扬声器</p>}
          </StepShell>

          {/* ④ 功放 */}
          <StepShell
            index={4}
            title="选择功率放大器"
            subtitle={!speakerChosen ? '请先选择扬声器' : commercial ? '商用配置功放数量手动填写' : hasPassive ? '根据扬声器功率与阻抗自动计算' : '所选扬声器均为有源，本步骤自动跳过'}
            active={activeStep === 3}
            done={done[3]}
            onJump={() => jumpTo(3)}
          >
            {commercial ? (
              commercialAmp ? (
                <>
                  <div className="card-grid">
                    <SelectionCard
                      title={commercialAmp.model}
                      subtitle={`${commercialAmp.scope} · ${commercialAmp.channels} 通道`}
                      badge={tierOf(commercialAmp.level)}
                      tags={[{ label: '数量规则', value: commercialAmp.qtyMode }]}
                      selected
                      onClick={() => {}}
                    />
                  </div>
                  <div className="qty-row">
                    <label>配置数量</label>
                    <QtyStepper value={ampQty} min={0} onChange={setAmpQty} />
                    <span className="qty-hint">数量手动填写，不做功率 / 台数自动试算</span>
                  </div>
                </>
              ) : <p className="empty">规则模板中缺少「商用套装」功放，请先在 V5「功放选型」表补充</p>
            ) : hasPassive ? (
              <>
                <div className="calc-strip">
                  <label>功率余量系数 <input type="number" step="0.1" min="1" value={margin} onChange={(e) => { setMargin(Number(e.target.value)); setAmpChoice(null) }} /></label>
                  <span>单只最大功率 <b>{maxSinglePower}W</b></span>
                  <span>无源数量 <b>{passiveCount}</b></span>
                  <span>阻抗 <b>{impValue}</b></span>
                  <span>所需每路 <b>{maxSinglePower * margin}W</b></span>
                </div>
                <div className="amp-list">
                  {ampResults.map((r) => {
                    const d = r.detail
                    const tier = tierOf(generalAmps.find((a) => a.model === r.model)?.level)
                    return (
                      <button
                        key={r.model}
                        className={`amp-card ${ampChoice?.model === r.model ? 'selected' : ''} ${!r.selectable ? 'disabled' : ''}`}
                        disabled={!r.selectable}
                        onClick={() => setAmpChoice({ model: r.model, mode: r.mode, qty: r.qty ?? 0, reason: r.reason })}
                      >
                        <div className="amp-card-head">
                          <strong>{r.model}</strong>
                          <span className="amp-head-flags">
                            {tier && <span className={`tier-badge tier-${tier.tone}`}>{tier.label}</span>}
                            <span className={`mode-pill ${r.mode === '桥接' ? 'bridge' : r.mode === '单通道' ? 'single' : 'none'}`}>{r.mode}</span>
                          </span>
                        </div>
                        <div className="amp-compare">
                          <div className="cmp-col">
                            <span className="cmp-label">单通道</span>
                            <span>{d.singlePower}W</span>
                            <span className={d.singleOk ? 'ok' : 'bad'}>{d.singleOk ? '满足' : '不足'}</span>
                            <span>{d.singleQty} 台</span>
                          </div>
                          <div className="cmp-col">
                            <span className="cmp-label">桥接</span>
                            <span>{d.bridgePower || '—'}W</span>
                            <span className={d.bridgeStatus === '满足' ? 'ok' : d.bridgeStatus === '禁止' ? 'warn' : 'bad'}>{d.bridgeStatus}</span>
                            <span>{d.bridgeQty} 台</span>
                          </div>
                        </div>
                        {r.selectable && r.mode !== '不可用' && (() => {
                          const perChannel = r.mode === '桥接' ? d.bridgePower : d.singlePower
                          const need = maxSinglePower * margin
                          const ratio = need > 0 ? perChannel / need : 0
                          return (
                            <div className="amp-margin">
                              <div className="amp-margin-top">
                                <span>功率余量</span>
                                <b className={ratio >= 2 ? 'ample' : ratio >= 1.5 ? 'fair' : 'tight'}>{ratio.toFixed(1)}×</b>
                              </div>
                              <div className="margin-track">
                                <div
                                  className={`margin-fill ${ratio >= 2 ? 'ample' : ratio >= 1.5 ? 'fair' : 'tight'}`}
                                  style={{ width: `${Math.min(100, Math.round((need / perChannel) * 100))}%` }}
                                />
                              </div>
                              <span className="margin-note">每路 {perChannel}W ÷ 所需 {need}W</span>
                            </div>
                          )
                        })()}
                        <p className="amp-reason">{r.reason}{r.selectable ? ` · 需 ${r.qty} 台` : ''}</p>
                      </button>
                    )
                  })}
                </div>
              </>
            ) : <p className="empty">有源扬声器无需功放，已自动跳过</p>}
          </StepShell>

          {/* ⑤ 路由 */}
          <StepShell
            index={5}
            title="选择信号路由方案"
            subtitle={!speakerChosen ? '请先选择扬声器' : commercial ? '两个路由套装均可选，所有设备数量手动填写' : hasActive ? (plan2Available ? '配置含有源扬声器，需选择路由套装（二选一）' : `扬声器总数 ${totalSpeakers} 只 > 16，方案二不可选，仅可选方案一`) : '无有源扬声器，本步骤自动跳过'}
            active={activeStep === 4}
            done={done[4]}
            onJump={() => jumpTo(4)}
          >
            {commercial || hasActive ? (
              <>
                <div className="card-grid">
                  {plans.map((p) => (
                    <SelectionCard
                      key={p.plan}
                      title={p.plan}
                      subtitle={p.available ? p.reason : undefined}
                      badge={routeTierOf(p.plan)}
                      selected={routePlan === p.plan}
                      disabled={!p.available}
                      disabledReason={!p.available ? p.reason : undefined}
                      onClick={() => setRoutePlan(p.plan)}
                    />
                  ))}
                </div>
                {routePlan && (() => {
                  const plan = plans.find((p) => p.plan === routePlan)
                  if (!plan || !plan.available) return null
                  const isPlan1 = plan.plan.includes('方案一')
                  const rows = data.routing.filter((r) => r.plan === routePlan).map((r) => {
                    const key = `${routePlan}::${r.model}`
                    return {
                      key, brand: r.brand, model: r.model,
                      desc: r.desc, brandConfirmed: r.brandConfirmed,
                      qty: getQty(key, routingFallback(r)),
                      autoValue: routingAutoValue(r),
                      onQty: (v: number) => setQty(key, v),
                      onReset: () => resetQty(key),
                    }
                  })
                  return (
                    <div className="plan-detail">
                      <div className="plan-detail-head">
                        <strong>{routePlan}</strong>
                        <span className={`auto-hint ${commercial ? 'fixed-hint' : ''}`}>
                          {commercial
                            ? '商用市场：所有设备数量请手动填写，不做自动计算'
                            : isPlan1
                              ? `扬声器总数 ${totalSpeakers} 只 → 输出卡 ${autoQty.outputCards} 张（${autoQty.outputCardChannels} 通道）${autoQty.gap > 0 ? `，缺口 ${autoQty.gap} → BOB2 ${autoQty.bob2} 台` : '，BOB2 无需配置'}`
                              : '套装内数量可手动填写'}
                        </span>
                      </div>
                      <ItemTable rows={rows} />
                    </div>
                  )
                })()}
              </>
            ) : <p className="empty">无有源扬声器，已自动跳过</p>}
          </StepShell>

          {/* ⑥ 引擎 */}
          <StepShell index={6} title="选择沉浸声核心引擎" subtitle={`三套方案任选其一（互斥）${commercial ? '，商用市场数量可手动填写' : ''}`} active={activeStep === 5} done={done[5]} onJump={() => jumpTo(5)}>
            <div className="card-grid">
              {engines.map((e) => (
                <SelectionCard
                  key={e.set}
                  title={e.set}
                  subtitle={e.items.map((i) => `${i.brand} ${i.model}`).join(' + ')}
                  metal={engineMetalOf(e.set)}
                  selected={engine === e.set}
                  onClick={() => setEngine(e.set)}
                />
              ))}
            </div>
            {engine && (() => {
              const set = engines.find((e) => e.set === engine)
              if (!set) return null
              const rows = set.items.map((i) => {
                const key = `${engine}::${i.model}`
                const parsed = parseInt(i.qty) || 1
                return {
                  key, brand: i.brand, model: i.model,
                  desc: i.desc, brandConfirmed: i.brandConfirmed,
                  // R25：商用市场套装数量放开手填；演出市场维持固定不可改
                  qty: commercial ? getQty(key, parsed) : parsed,
                  qtyFixed: !commercial,
                  onQty: commercial ? (v: number) => setQty(key, v) : (_v: number) => {},
                }
              })
              return (
                <div className="plan-detail">
                  <div className="plan-detail-head">
                    <strong>{engine}</strong>
                    <span className={`auto-hint ${commercial ? '' : 'fixed-hint'}`}>
                      {commercial ? '商用市场：套装内数量可手动填写' : '套装固定配置，各产品数量不可修改'}
                    </span>
                  </div>
                  <ItemTable rows={rows} />
                </div>
              )
            })()}
          </StepShell>
        </main>

        <aside className="side-col">
          {summaryCard}
        </aside>
      </div>

      {/* 手机端：底部悬浮配单按钮 + 弹出抽屉 */}
      <button className="mobile-summary-bar" onClick={() => setSummaryOpen(true)}>
        <span className="msb-label">配单清单</span>
        <span className="msb-count">{configCount} 项配置</span>
        <span className="msb-arrow">查看 ›</span>
      </button>
      {summaryOpen && (
        <div className="mobile-drawer-mask" onClick={() => setSummaryOpen(false)}>
          <div className="mobile-drawer" onClick={(e) => e.stopPropagation()}>
            <div className="mobile-drawer-head">
              <span>配单清单</span>
              <button onClick={() => setSummaryOpen(false)} aria-label="关闭">✕</button>
            </div>
            <div className="mobile-drawer-body">{summaryCard}</div>
            <button className="mobile-drawer-close" onClick={() => setSummaryOpen(false)}>收起</button>
          </div>
        </div>
      )}
    </div>
  )
}
