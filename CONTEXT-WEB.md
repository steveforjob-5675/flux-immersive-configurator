# FLUX 配单系统 · Web 开发接力文档（详细版）

> 面向**下一个任务会话**，专注 Web 开发部分。给人看的介绍在 `README.md`，简版恢复卡在 `CONTEXT.md`。
> 本文覆盖三块重点：① V5 规则模板的调用细节 ② UI 规格 ③ 部署方式与踩过的坑。
> **维护规则**：每次改动收尾，更新「当前状态」与「待办」两节；结构性规则变化时同步改对应章节。

---

## 0. 新会话恢复流程（第一件事按顺序做）

1. 读本文 `CONTEXT-WEB.md`
2. 读 `.workbuddy/memory/` 中日期最新的一篇日志（当前最新 `2026-12-01.md`）
3. 按「任务索引」只读对应层文件，不要整库扫

| 任务 | 只读这些文件 | 不要碰 |
|---|---|---|
| 数据 / 规则 | V5 Excel、`.FLUX沉浸声_第0期数据与规则模板_V5.ref/build.py`、`scripts/extract_data.py`、`src/data/dataset.json`、`src/types.ts` | 界面文件 |
| 逻辑 / 引擎 | `src/engine/matching.ts`、`src/types.ts` | 样式、组件 |
| UI / 界面 | `src/App.tsx`、`src/components/*.tsx`、`src/styles.css` | 引擎规则 |
| 场景示意图 / 卡片文案 | `assets/scenes/*.png|jpg`、`scripts/update_scene_images.py`、`src/config/sceneCards.ts` | `src/data/dataset.json`、`sceneImages.ts`（生成物） |
| 部署 / 发布 | `vite.config.ts`、`scripts/make_standalone.py`、git subtree / EdgeOne CLI | 组件细节 |

**技术栈**：React 18.3 + Vite 6 + TypeScript 5.7（`package.json`）；无路由库、无状态库、无 UI 库，全部原生 state + CSS。
**工作区绝对路径**：`/Users/gongjie/Documents/WorkBuddyProject/test`

---

## 1. 当前状态（每次收尾更新）

- 生效数据版本：`FLUX沉浸声_第0期数据与规则模板_V5.xlsx`（V1–V4 为历史，勿用）
- 生效数据规模：`scenes 3 / speakers 8 / subs 8 / amplifiers 3 / routing 5 / engines 5 / rules 26`
- 代码状态：Web 层已按 26 条规则适配完毕；`npm run build` 通过（33 模块），dist 与单文件 HTML 均已重新生成（2026-12-01，188910 bytes）；引擎断言 + 无头浏览器六条流程 + 本轮四条流程 × 桌面手机回归通过，对比度审计 0 处冲突；**未发布**
- 线上入口：workbuddy.host（主力，微信无警告）/ GitHub Pages（备用）/ EdgeOne（临时）/ 本地单文件（兜底）——**线上仍是旧版，需用户当次确认后才覆盖**
- 最近完成（2026-12-01）：① 规则层三轮升级（场景改名 + 商用场景、描述列、吸顶类别、第 3 款功放；商用配置固定绑定 ComTech-D、商用市场全部数量手填；第三轮修订 **R15：仅商用配置两套装恒可选，其余情况方案二仍受 16 只上限**）；② 网站适配：`matching.ts`（商用判定 / 功放筛选 / 路由限制）、`App.tsx`（六步流程、全手填、吸顶口径）、`SelectionCard` + `styles.css`；③ 全站配色合规修复（白字冲突 + 所有 <4.5:1 的浅字），规范已写入用户级与项目级长期记忆；④ 商用绑定喇叭默认数量兜底；⑤ R15 第三轮修订落地；⑥ **选项卡文案调整**：「最小数量」→「建议最小数量」（占位时隐藏）、界面去除强制/固定绑定字样、型号下有源/无源提示改为读 V5 描述栏、删除「产品说明待填写」占位；⑦ **V5 数据更新接入（用户改表后）**：型号/描述更新、等级列加徽章（旗舰金/专业银/商用铜）、路由方案一旗舰方案二专业、引擎三卡整卡金属色且**不带徽章**、`boundSub` 按等级消歧同名 COL800
- 待办：见文末「待办 / 下一步」

---

## 2. 数据链路：V5 Excel → dataset.json（重点）

### 2.1 唯一数据源与纪律

- **唯一数据源**是 `FLUX沉浸声_第0期数据与规则模板_V5.xlsx`，数据只在 Excel 里维护。
- `src/data/dataset.json` 是**生成物，禁止手改**——下次跑 `extract_data.py` 会被覆盖。
- 抽取脚本：`scripts/extract_data.py`（用 openpyxl，`data_only=True` 读公式的缓存值）。
- 模板生成脚本：`.FLUX沉浸声_第0期数据与规则模板_V5.ref/build.py`（34KB，openpyxl 生成整本 V5，含 31 条公式、数据验证、条件格式）。**改模板结构用这个脚本重新生成，不要手动改 Excel**。

### 2.2 改数据后的三步链路（顺序不可颠倒）

```bash
cd /Users/gongjie/Documents/WorkBuddyProject/test/flux-configurator
python3 scripts/embed_template.py    # assets/export_template.xlsx → base64（导出用）
python3 scripts/extract_data.py      # V5 Excel → dataset.json
npm run build                        # 生成 dist（含 tsc 类型检查）
python3 scripts/make_standalone.py   # 重新生成根目录单文件 HTML
```

注意：`extract_data.py` 里 `SRC` 和 `OUT` 是**绝对路径硬编码**，换机器要改第 5–6 行。

### 2.3 V5 各 Sheet 与抽取列映射（`extract_data.py` 逐行对照）

openpyxl 返回的 `r[n]` 是 0-based，`r[0]` 对应 Excel A 列。多数表第 1 行是表头、`start=2` 从数据行开始。

| Sheet | 起始行 | 字段映射（r[索引] → dataset 字段） |
|---|---|---|
| 应用场景 | 2 | `r[1]`→id, `r[2]`→name, `r[3]`→note（3 行；场景 ID 保持稳定，仅改显示名） |
| 主扩全频扬声器 | 2 | `r[1]`→scene, `r[2]`→model, `r[3]`→**level（新增：等级）**, `r[4]`→desc, `r[5]`→minQty, `r[6]`→drive, `r[7]`→powerW, `r[8]`→maxSpl, `r[9]`→impedance, `r[10]`→note（8 行） |
| 超低绑定 | 2 | `r[1]`→fullRange, `r[2]`→model, `r[3]`→**level（新增：等级）**, `r[4]`→kind（超低/吸顶）, `r[5]`→desc, `r[6]`→bind, `r[7]`→drive, `r[8]`→powerW, `r[9]`→maxSpl, `r[10]`→impedance, `r[11]`→recommendQty, `r[12]`→qtyRule, `r[13]`→note（8 行） |
| 功放选型 | 2 | `r[1]`→model, `r[2]`→**level（新增：等级）**, `r[3]`→channels, `r[4..7]`→ohm16/8/4/2, `r[8..10]`→bridge16/8/4, `r[11]`→note, `r[12]`→scope（通用/商用套装）, `r[13]`→qtyMode（自动试算/手动填写）（3 行） |

**等级列映射（2026-12-01 新增）**：`extract_data.py` 的 `clean()` 去掉型号/等级首尾空格（模板里 ` JBL VRX932-LAP` 带前导空格，不清理会导致绑定匹配失败）；等级原文归一在 UI 层 `App.tsx` 的 `tierOf`：含「旗舰」→金、含「专业」→银、含「商用」→铜。V5 里 `JBL COL800` 有两行（开放式舞台商用套装→Control 400 / 商用场景专业套装→8128），`boundSub(data, model, level)` 第三参按等级消歧。
| 信号路由 | **3** | `r[1]`→plan, `r[2]`→product, `r[3]`→desc, `r[4]`→qtyRule, `r[5]`→constraint, `r[6]`→note；额外派生 brand/model/brandConfirmed/autoKind |
| 沉浸声引擎 | **3** | `r[1]`→set, `r[2]`→product, `r[3]`→desc, `r[4]`→qty, `r[5]`→note；brand 固定 `"FLUX"`，model 取 `r[2]` 原文，brandConfirmed 固定 true |
| 匹配规则表 | 2 | `r[0]`→id, `r[1]`→step, `r[2]`→name, `r[3]`→type, `r[4]`→condition, `r[5]`→result, `r[6]`→status, `r[7]`→note |

**关键**：「信号路由」和「沉浸声引擎」从第 **3** 行开始，因为第 2 行是触发条件说明文字（不是数据）。其余表从第 2 行开始。改模板时不要把说明行插错位置，否则抽取会错位。

### 2.4 路由品牌/型号映射（`extract_data.py` 的 `BRAND_MODEL`）

V5 已把「产品 / 描述」拆成两栏；抽取时仅路由需要把「产品」文本拆成品牌+型号：

```python
BRAND_MODEL = {
    "BSS BLU-806DA":      ("BSS", "BLU-806DA", True),
    "Analog Input Card":  ("BSS", "Analog Input Card", True),
    "Analog Output Card": ("BSS", "Analog Output Card", True),
    "BOB2":               ("BSS", "BOB2", True),
    "SoundCraft Impact":  ("SoundCraft", "Impact", True),
}
```
新增路由产品必须在此表加条目，否则 brand 为空、页面出现「待确认」标记（`brandConfirmed=false`）。

**引擎不走此映射**：品牌统一 FLUX，型号取模板「产品」栏原文（用户已明确确认）。

### 2.5 路由自动数量标记（`AUTO_KIND`）

```python
AUTO_KIND = {"Analog Output Card": "outputCard", "BOB2": "bob2"}
```
只有这两项参与自动计算；其他项数量取 `qtyRule` 里的第一个数字。

### 2.6 V5 里不进入 dataset 但影响行为的规则

- 「功放计算」Sheet（31 条公式）：Excel 内可视化验算用；网页的等价逻辑写在 `matching.ts`，两边口径必须一致。
- 「匹配规则表」26 条：目前已抽进 `dataset.json`，但**页面不显示规则栏**（用户要求删除），仅作为数据留档。
- 备注信息：**页面任何 item 都不显示模板备注**（用户明确要求），note 字段只留在数据里。

### 2.7 数据与规则的确认口径（勿改）

- 超低推荐量按场景区分：`JBL PRX918XLF` 在演出市场（镜框式舞台）4 只、演出市场（开放式舞台）6 只（PRX919XLF 已全文删除）。
- 2026-12-01 新口径：场景为「演出市场（镜框式舞台）/ 演出市场（开放式舞台）/ 商用场景」；`Control 400`、`8128` 归类为**吸顶**而非超低；商用场景或选中 COL800 时步骤③应显示「吸顶」（规则 R23，UI 待适配）。
- 占位值：`？ 只起`（COL800 / CBT50 最小数量）、`待定`（吸顶推荐数量）会被 `parseQty` 解析为 0，官方数值补齐前不要当正式数据。网页层对商用配置做了兜底（`speakerQtyOf` / `bindQtyOf`）：占位解析为 0 时默认给 1，避免全频与吸顶喇叭不进配单清单、流程卡住；官方数值补齐后自动改用真实值。
- **卡片参数展示口径（2026-12-01）**：解析为 0 的数量参数不在选项卡显示——全频「建议最小数量」（原「最小数量」）、绑定卡「推荐数量」均如此；演出市场有有效数值时照常显示。选中后的数量行提示语同步改为「建议最小 N 只」。
- 扬声器功率 / 最大声压级目前是**参考值待官方规格校对**——校对后改 V5，再走三步链路。
- 品牌口径：引擎设备品牌全部 FLUX；路由设备品牌见 2.4 映射表。

---

## 3. 规则引擎（`src/engine/matching.ts`）

### 3.1 函数清单与签名

| 函数 | 入参 → 返回 | 规则 |
|---|---|---|
| `isCommercialConfig` | (scene, speakerModel) → boolean | **R23/R24/R25/R26 共用口径**：`scene.id='SCENE-COMMERCIAL'` 或 `scene.name='商用场景'` 或型号含 `COL800` |
| `commercialAmplifier` | (data) → Amplifier \| null | 取 `scope='商用套装'` 的功放（当前为 Crown ComTech-D） |
| `generalAmplifiers` | (data) → Amplifier[] | 排除商用套装，供演出市场自动试算（当前 2 款） |
| `availableSpeakers` | (data, sceneName) → Speaker[] | 按 scene 精确过滤 |
| `boundSub` | (data, fullRangeModel) → Sub \| null | 按 fullRange 强制绑定，一对一；`Sub.kind` 区分超低 / 吸顶 |
| `recommendSubQty` / `minSpeakerQty` | text → number | 用正则 `/\d+/` 取第一个数字（"15 只起"→15；「？ 只起」「待定」→0） |
| `evaluateAmplifiers` | (amps, AmpCalcInput) → AmpConclusion[] | 双模式试算，见 3.2；**仅演出市场调用** |
| `routePlans` | (data, speakerCount, commercial=false) → RoutingPlan[] | 按 plan 分组；**R15（第三轮修订）**：`commercial=true` 时两套装恒可选（豁免 16 只上限）；否则方案二在 `speakerCount > 16` 时 `available=false` 并给出上限原因，方案一恒可选 |
| `engineSets` | (data) → {set, items}[] | 按 set 分组，三套互斥 |
| `autoRoutingQty` | speakerCount → {outputCards, bob2, outputCardChannels, gap} | 见 3.3；**仅演出市场调用** |

### 3.2 功放判断（核心，勿随意改）

`AmpCalcInput = { maxSinglePowerW, passiveCount, impedance: '16Ω'|'8Ω'|'4Ω'|'2Ω', margin }`

- 所需每通道功率 `needPerChannel = maxSinglePowerW × margin`（margin 默认 1.5，UI 可改）。
- 单通道功率：按阻抗取 `ohm16/8/4/2`；桥接功率：2Ω 时为 0（禁止桥接），否则取 `bridge16/8/4`。
- 台数：单通道 `ceil(passiveCount / channels)`；桥接 `ceil(passiveCount / 2)`。
- 结论优先级（**用户确认口径**）：
  1. 单通道满足 → 选「单通道」（理由：台数少、成本低）
  2. 否则桥接满足 → 选「桥接」
  3. 否则 → 「不可用」（2Ω 时理由为"2Ω 禁止桥接且单通道不足"）
- `passiveCount` 只统计无源扬声器数量（有源不需要功放）；`maxSinglePowerW` 取无源扬声器中的最大功率。
- **已实现（R24/R25，2026-12-01）**：商用配置（场景 = 商用场景 或 全频含 COL800）**完全跳过 `evaluateAmplifiers`**，功放唯一绑定 `commercialAmplifier(data)`（ComTech-D，`scope='商用套装'`、`qtyMode='手动填写'`），台数由 `ampQty` state 手填；演出市场只在 `generalAmplifiers(data)` 两款通用功放里按上述逻辑试算，商用套装功放不会出现在演出市场列表。

### 3.3 路由自动数量

```ts
outputCards = min(ceil(speakerCount / 4), 3)   // 输入卡固定1张，总计≤4张 → 输出卡最多3张
outputCardChannels = outputCards * 4
gap = max(0, speakerCount - outputCardChannels)
bob2 = gap > 0 ? ceil(gap / 8) : 0             // BOB2 每台8通道，无上限
```

- **已实现（R15 第三轮修订 / R25，2026-12-01）**：`routePlans` **恢复**了方案二的 16 只上限，但仅对非商用配置生效；商用配置两套装恒可选并在卡片上写明「豁免 16 只上限」。`autoRoutingQty` 只在演出市场作为 fallback / 自动徽标使用。商用市场 `routingFallback` 返回固定起始值（BOB2=0 表示不配、其余=1）且 `routingAutoValue` 返回 undefined（不显示「自动 / ↺自动」徽标），所有数量由用户手填。`App.tsx` 用 `useEffect` 在已选方案因数量变化变为不可选时清空 `routePlan`，避免配单清单残留失效方案。

### 3.4 流程跳转规则

- 演出市场：有源扬声器 → 跳过功放（step 4）；无源扬声器 → 跳过路由（step 5）。
- 两个跳过判定都依赖 `speakerChosen = !!speaker && subQty >= 0 && !!sub`（早期版本因缺这个判断导致步骤条误显"跳过"，已修复）。
- **已实现（R26，2026-12-01）**：商用配置下 `skipped[3]` / `skipped[4]` 恒为 false，`done[3]` 由 `ampQty > 0` 判定、`done[4]` 由 `!!routePlan` 判定，④功放与⑤路由**都显示、都不跳过**，且步骤⑤的 body 不再受 `hasActive` 限制。规则表 R26 仍标「待确认」，待用户最终复核。
- 注意 R15 的「两套装恒可选」**只适用于商用配置**，且**没有**取消演出市场「有源才进路由」的跳转口径；演出市场（有源配置）下扬声器总数 > 16 时方案二禁用，仅方案一可选。

---

## 4. UI 规格（重点）

### 4.1 状态管理（`src/App.tsx`）

```ts
scene, speaker, speakerQty, sub, subQty, margin=1.5,
ampChoice, ampQty=1, routePlan, engine,
qtyOverrides: Record<"作用域::型号", number>,   // 所有数量手改的统一机制
summaryOpen                                     // 手机抽屉
// 派生：commercial = isCommercialConfig(scene, speaker?.model)
//       bindLabel = commercial ? '吸顶扬声器' : '超低频扬声器'
//       stepLabels = STEP_LABELS 副本，商用时第 3 项改为「吸顶」
```
- `setQty(key, v)` / `resetQty(key)` / `getQty(key, fallback)` 三个辅助函数管理覆盖值；`routingFallback(r)` / `routingAutoValue(r)` 统一路由明细与配单清单的数量口径，避免两处不一致。
- **演出市场**：功放台数 = 自动试算；路由输出卡 / BOB2 自动量；引擎套装数量固定不可改（`qtyFixed: true`）。
- **商用市场（R25）**：功放台数走独立 `ampQty` state；路由逐项、引擎逐项全部走 `qtyOverrides` 手填（`qtyFixed: false`）；全频 / 吸顶数量仍由用户手填，但模板占位解析为 0 时自动兜底为 1，不再卡住流程。
- **步骤③绑定口径（用户 2026-12-01 确认「保持自动绑定」）**：`selectSpeaker` 用 `boundSub` 自动带出与全频强制绑定的唯一型号并置为已选（`selected` 写死、`onClick` 空函数），不增加点选动作；`subQty` 用 `bindQtyOf` 取推荐量（商用占位 0 → 兜底 1）。演出市场沿用超低推荐量不变。
- **R15 失效方案清理（2026-12-01 第三轮）**：`plans` 由 `useMemo([totalSpeakers, commercial])` 派生；`useEffect([plans, routePlan])` 检测当前 `routePlan` 对应的方案是否 `available=false`，是则 `setRoutePlan(null)`，流程退回步骤⑤等待改选。渲染时 `plan.available` 也是明细展示的前置条件（双保险）。
- 回退清除逻辑 `jumpTo(target)`：从目标步往前逐步清空后续 state（target≤0 全清、≤1 清 speaker 及以下、…、≤5 清 engine）；`target<=2` 时额外重置 `ampQty=1` 并清空 `qtyOverrides`。**`target===2` 时不再清空 sub**：重新用 `boundSub` + `bindQtyOf` 恢复绑定型号与数量（否则点步骤条「点击修改」回到③会把绑定清空）。`selectScene` / `selectSpeaker` 清零数量与覆盖值。

### 4.2 六步结构（`STEP_LABELS = ['场景','全频','超低','功放','路由','引擎']`，商用时第 3 项派生为「吸顶」）

| 步 | 标题 | 关键 UI |
|---|---|---|
| ① | 选择应用场景 | **方案一 · 图片置顶卡片（2026-12-02 用户确认）**：3 卡并列（镜框式 / 开放式 / 商用），每卡「示意图 + 图注 + 场景名 + 用途说明 + 特点标签」，数量由 `data.scenes.length` 动态显示；图片与文案可配置（见 4.2a） |
| ② | 选择主扩全频扬声器 | 卡片副标题读 V5 `desc`（空则不显示，不再有「有源/无源」提示或「产品说明待填写」占位）；tags 为 **建议最小数量**（解析为 0 即隐藏，如商用「？ 只起」）/功率/最大声压级 → 选中后出现 `QtyStepper` |
| ③ | 匹配超低频 / **吸顶**扬声器 | 标题与步骤条随 `commercial` 切换；单卡展示，副标题同样读 `desc`；「推荐数量」在「待定」时隐藏；**界面不显示强制绑定字样，绑定逻辑仍在引擎层**；商用时隐藏「恢复推荐」按钮并提示手填 |
| ④ | 选择功率放大器 | 演出市场：`calc-strip` 计算条 + `amp-card` 列表（单通道/桥接对比 + 功率余量条）；**商用：单张 ComTech-D 卡片（副标题仅「商用套装 · 4 通道」）+ `ampQty` 手填 `QtyStepper`，无计算条、无自动试算、无「固定绑定」字样** |
| ⑤ | 选择信号路由方案 | 2 方案卡片；**仅商用配置恒可选**（卡片写明「豁免 16 只上限」），其余情况扬声器总数 > 16 时方案二禁用并显示原因、步骤副标题提示「仅可选方案一」；选中后 `ItemTable` 逐项明细；演出市场自动项显示"自动/↺自动"，**商用全部手填且无自动徽标**；商用 ⑤ 不再因全无源而跳过。禁用卡片用 `subtitle=undefined` + `disabledReason` 避免原因文字重复 |
| ⑥ | 选择沉浸声核心引擎 | 3 套互斥卡片 → 选中后 `ItemTable`；演出市场数量列显示"× N 件 [固定]"，**商用数量可手填** |

### 4.2a 场景卡片图片 / 文案配置（2026-12-02 新增）

- **换图**：替换 `assets/scenes/` 下的 `proscenium.png` / `open-stage.jpg` / `commercial.jpg`（文件名与 `scripts/update_scene_images.py` 的 `IMAGES` 映射一致）→ 运行 `python3 scripts/update_scene_images.py` → `npm run build` → `python3 scripts/make_standalone.py`。脚本把图片转 base64 写入 `src/data/sceneImages.ts`（**生成物，禁止手改**），图片因此烘进 JS bundle，单文件 HTML 双击即可显示，无外部依赖。
- **改文字**：直接编辑 `src/config/sceneCards.ts` 的 `SCENE_CARD_VISUALS`（按场景 id 索引，`imageKey` / `caption` 图注 / `desc` 用途说明 / `tags` 特点标签可增删）→ build + make_standalone。与图片生成脚本解耦。
- 样式：`.card-grid.scene-grid`（三列，手机端单列）、`.select-card.scene-card`、`.card-media`（158px / 手机 190px，`object-fit:contain` 完整显示不裁切）、`.media-cap`（左下角图注，深字浅底）。
- 2026-12-02 已验证：桌面 1280 + 手机 390 × 初始/选中态，图片加载正常、0 处低对比度、0 水平溢出。

### 4.3 组件契约（`src/components/`）

- `StepShell`：props `{index, title, subtitle, active, done, onJump, children}`；done 时标题栏可点击回退，`(active||done)` 才渲染 body。
- `SelectionCard`：`{title, subtitle?, tags?, badge?, metal?, media?, selected, disabled?, disabledReason?, onClick}`；disabled 显示原因。`media?: {src, alt, caption?}` 传入后卡片切换为「图片置顶」布局（`.scene-card`，文字包进 `.card-text`）；**不传 media 时 DOM 结构与传统卡片完全一致**，其他步骤不受影响。`tags` 现支持 `{label,value}`（渲染「标签: 值」）或纯字符串（直接显示，场景卡片用）。**`description` prop 已移除**（2026-12-01 用户要求删除「产品说明待填写」），`.select-card-desc` 样式同步删除；V5 描述栏改由调用方放入 `subtitle`（步骤②③扬声器卡片），为空时不渲染该行。`badge: {label, tone}` 渲染等级徽章（步骤②③④⑤产品/路由卡）；`metal: 'gold'|'silver'` 用于引擎整卡金属色，**引擎卡不传 badge**（用户 2026-12-01 看样章后明确要求）。样式见 `.tier-badge/.tier-gold/silver/copper` 与 `.select-card.metal-gold/.metal-silver`。
- `QtyStepper`：`{value, min=0, onChange, recommend?, recommendLabel?}`；`− 数字 +` + 可选"恢复推荐"按钮。
- `ItemTable`：`rows: {key, brand, model, desc, brandConfirmed?, qty, qtyFixed?, autoValue?, onQty, onReset?}[]`；四列「品牌 / 型号 / 产品说明 / 数量」，`brandConfirmed=false` 时显示"待确认"角标。

### 4.4 设计令牌（`src/styles.css` 顶部 `:root`）

```
--navy #0b2a4a  --navy-2 #123b63  --blue #1e5aa8  --accent #1f68c5
--bg #f4f7fb  --card #fff  --line #dbe3ee  --text #1a2733  --muted #5a6b80
--ok #0a7450  --bad #c0392b  --warn #8a6200

（2026-12-01 调整：accent/muted/ok/warn 全部加深以满足 WCAG AA 4.5:1；
 配套还有描述占位 #56677d、桥接 pill #8a5200、功率余量 fair 文字 #96620a。）
```

- 字体栈：`-apple-system, BlinkMacSystemFont, "Segoe UI", "PingFang SC", "Microsoft YaHei"`。
- 桌面布局：`.layout` 为 `grid-template-columns: minmax(0,1fr) 300px`，右侧 `.side-col` sticky 配单清单。
- 顶栏深蓝渐变 + 白字；进度条 `.progress-strip`；步骤条 `.stepper` 横向排布。

### 4.5 响应式断点

| 范围 | 布局 |
|---|---|
| >900px | 双栏：主内容 + 右侧 sticky 配单清单 |
| 601–900px | 单列，配单清单留在内容流底部 |
| ≤600px | 单列 + 底部悬浮「配单清单」按钮 + 弹出抽屉；步骤条横向滚动（第 6 项需滑动，属正常设计） |

手机端关键实现：
- `html, body { -webkit-text-size-adjust: 100%; overflow-x: hidden }` 防 iOS 缩放与溢出兜底。
- 数量输入框 `font-size: 16px` 防 iOS 聚焦自动放大。
- `.item-row` 用 `grid-template-areas` 改卡片式排列，`.item-head` 隐藏。
- 抽屉 `.mobile-drawer { max-height: 82vh; padding-bottom: calc(14px + env(safe-area-inset-bottom)) }`。
- `.mobile-drawer-body .summary-card h3 { display: none }` 避免标题重复。

### 4.6 UI 明确要求（用户拍板，勿擅自加回）

- 页面**不显示任何模板备注 / 规则栏**（"当前生效规则"栏已删除）。
- 品牌统一 FLUX（引擎）；路由品牌见 2.4。
- 产品说明栏内容必须与 V5「描述」栏一致。
- 引擎套装内数量：**演出市场固定不可修改**；**商用市场按 R25 放开手填**（2026-12-01 已实现，待用户最终复核此条是否覆盖原口径）。
- 顶栏只保留 FLUX 标识与主标题「沉浸声系统智能配单」；「数据与规则 V5」徽章与「第一阶段 · 六步递进选型」副标题**用户已要求去除**（2026-12-01），勿再加回。
- **★ 配色硬性规范（用户 2026-12-01 明确要求，以后不得再出现同类问题）**：整个页面不允许出现白色字体与背景冲突。白字 `#fff` 只许落在对比度 ≥4.5:1 的深色底（navy / blue / accent / ok）；白底与浅蓝底一律用深色文字，占位文字、禁用态文字同样不得用浅灰或半透明白字。全站文字须达 WCAG AA（小字 ≥4.5:1、大字号 ≥3:1）；**禁止用 `opacity` 整体淡化内容**（会把文字一起变淡），禁用态改「浅底 + 深字」。该规范已写入 `styles.css` 顶部注释，勿删。
- 每次改 UI 后必须跑真实渲染的对比度审计（无头 Chrome 遍历文本节点，桌面 + 手机 × 商用流程 / 演出市场无源 / 演出市场有源），0 处低对比度才算通过。

### 4.7 UI 历史改进（第一档三项，已实施）

进度条（`progressPct` = 完成+跳过 / 6）、数量步进器（QtyStepper 组件）、功放余量可视化（`ratio = perChannel / need`，≥2 绿 ample / 1.5–2 黄 fair / <1.5 红 tight）。

---

## 4.8 配单导出 Excel（`src/export/`）

- 方案：模板驱动 + 纯前端填充，库用 ExcelJS。**正式模板已到位（2026-12-01，用户提供的 `Book1.xlsx`，已复制到 `assets/export_template.xlsx`），旧的占位符临时模板架构已废弃**。
- 正式模板版式（Sheet1）：B5 标题、第 6 行表头 No/Name/Model/QTY/Remark、数据区从第 7 行起；分组顺序 **D 扬声器 → C 功放（用户拍板新增）→ B 路由 → A 引擎**；每组 1 行组标题（B=组代码，C:F 合并黄底写套装等级）+ N 行明细。模板含 465KB EMF 图片、列宽 A-G、深蓝表头 #237AAE、黄底 #FFD34E、灰底 #E5E2DF、米底 #FFFBEF。
- 用户拍板口径：① 功放新增 C 组；② 组标题按实际套装等级动态填（旗舰/专业/商用套装）；③ B5 去"例2"并加场景名（"项目配置清单 · <场景>"）。**Remark 栏已去掉**：明细 E:F 合并为数量列、F 无内容、合并区米色；表头 E6:F6 合并为 QTY；r5 图片上重复的 Model/QTY/Remark 已清空。
- 文件职责：`types.ts`（ExportRow{name,model,qty}/ExportGroup{code,title,rows}/ExportData{sceneName,date,groups}）/`tier.ts`（等级归一，从 App 抽出共享）/`buildExportData.ts`（六步状态→四组清单，名称取产品描述、型号带品牌，数量由 App 解析后传入）/`templateMap.ts`（结构映射：工作表/标题格/表头行/数据起始行/样板行/列号/组合并列/组顺序，**换模板只改这里**）/`fillTemplate.ts`（快照样板行样式→清数据区旧值与合并→逐组写组标题+明细→标题拼场景→Blob）。
- 模板链路：`assets/export_template.xlsx` → `scripts/embed_template.py` → `src/data/exportTemplate.ts`（生成物）→ `fillTemplate.ts` 用 `atob` 还原。**构建顺序必须 embed_template.py → npm run build → make_standalone.py**，反了会把旧模板 base64 烘进 bundle。
- App 侧：`handleExport` 组装 ExportInput → buildExportData → fillTemplate → URL.createObjectURL + a.download；文件名 `FLUX配单清单_<场景>_<日期>.xlsx`；**路由/引擎项过滤 `qty > 0`**，与页面配单清单同口径（否则数量为 0 的 BOB2 会进导出）；导出中/已导出按钮态用深字浅底，不用 opacity。
- 验证方法：无头浏览器注入 hook 拦截 `URL.createObjectURL` 拿 Blob → FileReader 读 base64 写入 DOM → dump-dom 提取落盘 → openpyxl 断言分组结构/组标题/型号/数量/描述/B5 标题/样例残留/组标题合并/表头配色/EMF 图片存在。
- 坑：ExcelJS 无 `CellStyle` 导出类型，样式快照用 `Record<string,unknown>`；`node_modules/@types/@types/` 嵌套会导致 TS2688，删掉即可；ExcelJS 使 JS bundle 从 172KB 增至 1.13MB（单文件 HTML 1.69MB），符合预期；npm 在沙箱里 rename 失败，ExcelJS 需在 /tmp 独立缓存安装后 cp 进 node_modules。

---

## 5. 部署方式汇总（重点）

### 5.1 四个入口对比

| 入口 | 用途 | 更新方式 | 限制 |
|---|---|---|---|
| **workbuddy.host** | 主力，微信转发用 | 用户明确要求后重新发布同一 dist，链接不变 | 依赖平台运营；微信无警告 |
| **GitHub Pages** | 备用 + 代码托管 | `git subtree split` 更新 gh-pages 分支 | github.io 微信弹"非微信官方网页"警告 |
| **EdgeOne Makers** | 临时验证 | `edgeone makers deploy ./dist -n flux-immersive-configurator -e production`（CLI 已登录） | 免费版大陆节点链接仅 3 小时有效，过期 401 |
| **单文件 HTML** | 本地双击 / 发给别人 | `make_standalone.py` | 无网络依赖，最稳兜底 |

### 5.2 给第三方部署的交付规则

- 纯静态托管（腾讯云 EdgeOne / COS / CloudBase / Nginx）：给 `dist/` **里面的内容**（`index.html` + `assets/`），传网站**根目录**——不是传 `dist` 文件夹本身，否则路径变 `/dist/assets/...` 会白屏。
- `vite base='./'`（相对路径），放子目录也能加载资源。
- 无 URL 路由（六步是 React state），**不需要配 404 回退 / rewrite**。
- 若对方要做 Git 自动构建部署：给完整源码 `flux-configurator/`（含 package.json、src、dataset.json），不能只给 dist。
- 最简单：给单文件 HTML（177KB），双击即用、丢服务器根目录就是首页。

### 5.3 GitHub Pages 更新步骤

```bash
cd /Users/gongjie/Documents/WorkBuddyProject/test
# 重新 build 后：
git subtree split --prefix=flux-configurator/dist -b gh-pages-tmp
git push origin gh-pages-tmp:gh-pages
git branch -D gh-pages-tmp
```
线上地址：`https://steveforjob-5675.github.io/flux-immersive-configurator/`

### 5.4 EdgeOne 部署记录

- CLI 安装：`npm install -g edgeone`（本机在 `~/.local/bin` 全局 node 目录），用 `.npm-cache` 避开权限问题。
- 登录：`edgeone login --site china`；首次报 "Makers is not enabled"，用户开通后重登成功。
- 账号：100055845808，工作区 `makers-workspace` (`zone-3y1vx05efz9u`)，Free/Active，凭证在 `~/.edgeone`。
- 项目 ID `makers-plrxvgymkn8d`，部署 ID `dprp21v15lex`。
- **CLI 无域名管理命令**（Action 列表里没有），自定义域名必须在网页控制台添加。

### 5.5 自定义域名申请（进行中）

- 公司域名 `harmanpro.net`（哈曼经销商平台，腾讯云 DNSPod，国内节点，大概率已备案）。
- 拟用子域名 `flux.harmanpro.net`，申请说明：`FLUX配单系统_自定义域名申请说明.md`。
- EdgeOne 控制台已添加该域名，TXT 验证记录（已填入文档）：
  - 主机记录 `edgeonereclaim.flux`，记录值 `reclaim-l834n5q4lfmtvpvwun164c8qu6jmmcxur`
- **待 IT 在 DNSPod 加 TXT → 生效后回 EdgeOne 点验证 → 显示 CNAME 值 → 再填进文档加 CNAME 记录**。

### 5.6 微信警告结论

- github.io 无 ICP 备案 → 微信弹"非微信官方网页"警告，非网站故障。
- workbuddy.host（CNAME 到腾讯云 CLB 北京节点 `49.233.240.214`）微信不弹警告，确认为主力。
- 公众号 JS 接口安全域名方案要求域名 ICP 备案，github.io 无法满足，已放弃。
- 免费国内托管调研：Gitee Pages / CODING Pages 已下线；Vercel 国内被墙；EdgeOne 免费但链接 3 小时。结论：维持多入口，不折腾。

---

## 6. 已知坑（血泪史，勿重踩）

| 现象 | 原因 / 解法 |
|---|---|
| `dataset.json` 手改后失效 | 生成物，每次被 `extract_data.py` 覆盖；改 Excel |
| npm 全局缓存 EACCES | `npm install --cache ./.npm-cache` |
| `file://` 打开 index.html 白屏 | module 脚本跨域被拦；用单文件版（去 `type="module"`、脚本放 `</body>` 前） |
| 单文件 React #299 错误 | 脚本在 `<head>` 执行找不到 `#root`；移到 `</body>` 前 |
| CDP 点击 React 元素无效 | 用 `dispatchEvent(new MouseEvent('click',{bubbles:true}))`，`el.click()` 不触发合成事件 |
| 步骤条误显"跳过" | 缺 `speakerChosen` 判断，已修 |
| 手机端数量行比例突变 | `QtyStepper input { flex:1 }` 被撑到 266px；改固定 56px + `flex:none` |
| 禁用按钮白字看不清 | `#c8d2df` 底白字对比度 1.53；改深灰蓝字 `#405266` |
| 手机抽屉标题重复 | `.mobile-drawer-body .summary-card h3 { display:none }` |
| EdgeOne 401 | 预览链接 3 小时过期，重新生成即可，非网站故障 |
| 本地 curl GitHub Pages SSL 抖动 | 偶发，重试即通 |
| 微信打开 github.io 警告 | 境外域名无备案，属平台策略 |
| 无头浏览器 `--dump-dom` 校验渲染文本误判 | 内联 JS bundle 里也含 dataset 全部字符串，必须先正则剥离 `<script>...</script>` 再断言；自动点数量按钮要按 `.step-card` 索引定位，否则会误点其它步骤的「+」。更稳妥的做法是取 `document.body.innerText` 做包含判断 |
| 无头浏览器改 React 受控数量 input 无效 | 直接 `inp.value='20'` 会被 React value tracker 吞掉；须用 `Object.getOwnPropertyDescriptor(HTMLInputElement.prototype,'value').set.call(inp,'20')` 再 `dispatchEvent(new Event('input',{bubbles:true}))`；多个动作间隔 ≥150ms 让 React 完成重渲染 |
| 白字 / 浅字压在浅底上看不清 | 曾出现在 `.select-check`（白字无深色底）、`.step-num.checked` 绿底白字 4.36:1、`.select-check.on` 蓝底白字 3.87:1、`--muted` 白底 4.28:1、描述占位 `#93a2b4` 仅 2.6:1。已按 4.6 规范全量修掉，新增 UI 必须复跑对比度审计 |
| 无头截图进度条显示为空 | `.progress-fill` 有 `transition: width .25s`，虚拟时间下可能卡在 0 宽度；截图前注入 `*{transition:none!important}` 即可，并非样式退化 |
| 用户看到「产品型号都是白字」但本地实测 0 处白字 | 2026-12-01 排查：本地单文件 HTML / dist 全六步渲染后型号文字为 `#000` / `#1a2733` / `#123b63`，V5/V3 Excel 型号列为 `#1A1A1A`，均 0 处低对比度；线上 GitHub Pages 仍引用旧资源 `index-Dg_KiHM4.js` / `index-DOtQ4E_b.css`。用户确认是**预览工作空间渲染问题**，代码无需修改。遇到此类反馈先用无头浏览器取 computed color 与线上资源名对比，别直接改配色 |

---

## 7. 待办 / 下一步

- **当前状态（2026-12-01）**：网站已按 26 条规则（含第三轮 R15 修订）适配完毕，`npm run build` 与 `make_standalone.py` 已执行；引擎断言 26 条 + 无头浏览器六条流程（商用 21 只 / 商用 2 只 / 演出市场 24 只 / 演出市场 9 只 / 全无源 / 已选方案超限失效）桌面与手机共 10 组渲染回归通过；其中 9 组做对比度审计，1123 个文本节点 0 处低对比度、0 处白字冲突。**本轮选项卡文案调整**另做 6 组桌面/手机渲染、22 条断言全过，780 个文本节点对比度审计 0 处冲突。**线上仍是旧版，未发布**。
- **等用户复核两处口径**：① R26 商用配置下 ④功放 与 ⑤路由 两步都显示、不再互斥跳过（已按规则实现）；② R25 商用市场沉浸声引擎套装数量放开手填（演出市场仍固定）。另：R15 第三轮修订后「两套装恒可选」只适用于商用配置，演出市场「有源才进路由」的跳转口径仍保留。
- **下一步**：上述口径复核通过 → 用户当次明确要求后覆盖线上（workbuddy.host / GitHub Pages），或按需补 V5 描述栏与占位数值。**注意**：描述栏填入 V5 后会自动显示在步骤②③卡片副标题（当前为空故不显示），不需要改代码。
- **待用户校对**（影响功放计算准确性）：扬声器功率 / 最大声压级仍为参考值，需官方规格书数值；新增型号（VRX932-LA/LAP、COL800、CBT50、Control 400、8128）与 Crown ComTech-D 参数同为参考值；COL800/CBT50 最小数量与吸顶推荐数量仍为占位。
- **候选下一步**（需用户确认做哪个）：
  - 第 5 期：配单导出 Excel —— **已完成**（2026-12-01 正式模板 Book1.xlsx 接入，分组清单 D/C/B/A、标题带场景、Remark 栏去除（E:F 合并为数量列）、EMF 图片与配色保真；三条导出流程 + UI 回归验证通过；未发布）
  - 第 2 期：产品分类浏览 / 详情
- **进行中**：`flux.harmanpro.net` 自定义域名 DNS 配置（等 IT 加 TXT → 验证 → 补 CNAME）。
- **仓库状态**：`FLUX配单系统_自定义域名申请说明.md`、`CONTEXT.md`、`PROJECT-TEMPLATE.md`、`CONTEXT-WEB.md`、`flux-configurator/.gitignore` 尚未提交，下次提交一并纳入。
- **发布纪律**：覆盖线上链接（尤其 workbuddy.host）前必须用户当次明确确认。

---

## 8. 收尾动作（每个任务做完必做）

1. 更新本文「当前状态」和「待办」两节（必要时更新 `CONTEXT.md`）
2. 追加一条日志到 `.workbuddy/memory/YYYY-MM-DD.md`
