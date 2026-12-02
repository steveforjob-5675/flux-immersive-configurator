# FLUX 沉浸声配单系统 · AI 会话接力卡

> 给**下一次 AI 会话**看的恢复卡（给人看的介绍在 `README.md`）。
> **维护规则**：每次改动收尾，更新「当前状态」和「待办」两节；其余章节只在规则变化时改。

## 一句话定位

Harman 应用工程师用的沉浸式音响配单工具。React 18 + Vite 6 + TypeScript，六步选型（场景→全频→超低/吸顶→功放→路由→引擎），前序选择自动过滤后续产品，数据来自 Excel 模板。

## 当前状态（每次收尾更新）

- 生效数据版本：`FLUX沉浸声_第0期数据与规则模板_V5.xlsx`（V1–V4 为历史版本，勿用）
- 线上入口：workbuddy.host（主力，微信无警告）/ GitHub Pages（备用）/ 本地单文件 HTML（兜底）
- 最近完成（2026-12-01）：① 规则文件三轮升级（场景/产品/吸顶/第 3 款功放；商用配置固定绑定 ComTech-D、商用市场全部数量手填；第三轮修订 R15：**仅商用配置路由两套装恒可选，其余情况方案二仍受 16 只上限**），规则 26 条；② 按最新规则完成 Web 层适配（matching.ts + App.tsx + 组件/样式）；③ 全站配色合规修复；④ 商用绑定喇叭默认数量兜底修复；⑤ 选项卡文案调整（「建议最小数量」/去绑定字样/描述栏驱动副标题/删占位行）；⑥ **V5 数据更新接入**：全频/绑定/功放新增「等级」列、型号更新、描述填实 → 界面同步型号与描述，选项卡加等级徽章（旗舰金/专业银/商用铜），路由方案一=旗舰/方案二=专业，引擎三卡整卡金属色且**不带徽章**（用户看样章后明确要求）；`boundSub` 增加等级参数消歧同名 COL800 的两种绑定；⑦ **2026-12-02 场景选择改为方案一图片置顶卡片**（用户确认样张后实施），图片与文案解耦配置，详见 CONTEXT-WEB.md 4.2a
- 当前数据规模：scenes 3 / speakers 8 / subs 8 / amplifiers 3 / routing 5 / engines 5 / rules 26
- 代码状态：`npm run build` 通过（44 模块），dist 与单文件 HTML 均已重新生成（2707435 bytes，含三张场景图 base64）；对比度审计（桌面/手机 × 初始/选中态）0 处冲突、0 水平溢出；**未发布**（发布需用户当次明确确认）
- 待办：见文末「待办 / 下一步」

## 新会话恢复流程（第一件事）

1. 读本文件
2. 读 `.workbuddy/memory/` 中日期最新的一篇日志（如 `2026-11-30.md`），按 `##` 小节定位
3. 按下方「任务索引」确认本次任务要读哪些文件，只读相关层，不要整库扫

## 任务索引（按任务只读对应层）

| 任务 | 负责文件 | 不要碰 |
|---|---|---|
| 数据 / 规则 | Excel 模板 V5、`.FLUX沉浸声_....ref/build.py`、`scripts/extract_data.py`、`src/data/dataset.json` | 界面文件 |
| 逻辑 / 引擎 | `src/engine/matching.ts`、`src/types.ts` | 样式、组件 |
| UI / 界面 | `src/App.tsx`、`src/components/*.tsx`、`src/styles.css` | 引擎规则 |
| 等级徽章 / 金属卡 | `scripts/extract_data.py`（level）、`App.tsx`（tierOf/routeTierOf/engineMetalOf）、`SelectionCard.tsx`（badge/metal）、`styles.css`（tier-*/metal-*） | 匹配规则 |
| 场景示意图 / 文案 | `assets/scenes/*.png|jpg`、`scripts/update_scene_images.py`、`src/config/sceneCards.ts` | `src/data/sceneImages.ts`（生成物） |
| 部署 / 发布 | `vite.config.ts`、`package.json`、`scripts/make_standalone.py`、git subtree | 组件细节 |

开场白示例：`先读 CONTEXT.md 和最新日志，然后做 UI 任务，改一下 SelectionCard 的选中态`

## 关键链路（别记在脑子里）

**改了 Excel 模板后**，按顺序跑：

```bash
cd flux-configurator
python3 scripts/embed_template.py    # 配单 Excel 模板 → base64（导出功能用）
python3 scripts/extract_data.py      # Excel → dataset.json
npm run build                        # 生成 dist
python3 scripts/make_standalone.py   # 重新生成单文件 HTML
```

**正式配单模板已到位**（2026-12-01，用户提供的 `Book1.xlsx`，分组式清单 D 扬声器/C 功放/B 路由/A 引擎）：已替换 `assets/export_template.xlsx`，`src/export/templateMap.ts` 改为结构映射。以后换模板：替换模板文件 → 按新模板改 `templateMap.ts` 的版式参数（工作表/标题格/表头行/数据起始行/样板行/列号/组序）→ 跑上面四步（**顺序不可颠倒**，embed 必须在 build 之前，否则 bundle 烘入旧模板）。导出逻辑无需改。

**更新线上**：dist 重新构建后，GitHub Pages 用 `git subtree split --prefix=flux-configurator/dist -b gh-pages-tmp` 再 push 到 `gh-pages` 分支；workbuddy.host 需用户当次明确要求发布后重新部署同一 dist（链接不变）。EdgeOne 仅在需要临时预览时部署。

## 关键决策与原因

- **三层解耦**：数据层（dataset.json）/ 引擎层（matching.ts）/ 界面层（App+components），规则参数化、数据外置，保证可修改性。
- **vite base='./'**：GitHub Pages 是项目子路径，绝对路径会 404。
- **单文件 HTML 兜底**：客户离线双击即用，内联 JS 必须去掉 `type="module"` 且放到 `</body>` 前。
- **数据只在 Excel 维护**：`dataset.json` 是生成物，禁止手改，否则下次抽取会被覆盖。
- **功放自动判断**：单通道与桥接都算，都满足优先单通道；2Ω 禁止桥接。
- **品牌口径**：引擎设备品牌统一 FLUX；路由设备的少数推断品牌已确认。
- **GitHub Pages 微信警告**：github.io 无 ICP 备案被微信拦截，故主力用 workbuddy.host。
- **EdgeOne 免费版**：大陆节点链接仅 3 小时有效，只适合临时验证。
- **模板格式**：继续用 xlsx + openpyxl（Numbers 自动化受权限限制且破坏数据流）。

## 已知坑

- `dataset.json` 是生成物，手改会被 `extract_data.py` 覆盖。
- npm 全局缓存有 root 残留导致 EACCES，装依赖用 `npm install --cache ./.npm-cache`。
- CDP 点击 React 元素必须 `dispatchEvent(new MouseEvent('click',{bubbles:true}))`，`el.click()` 不触发合成事件。
- EdgeOne 预览链接过期返回 401「鉴权失效」，非网站故障。
- 本地 `curl` GitHub Pages 偶发 SSL 抖动，重试即可。
- `curl` 验证页面时注意单文件版用 `file://`，线上版用 https 链接，别混。

## 待办 / 下一步

- **当前状态（2026-12-01）**：网站已按 26 条规则适配完毕并本地验证通过。第三轮修订 R15 已落地：`routePlans` 仅在 `commercial=true` 时豁免 16 只上限，其余情况方案二按扬声器总数 >16 禁用；已选方案因数量变化失效时由 `useEffect` 自动清空。等待用户复核两处口径：① R26 商用配置下 ④功放 与 ⑤路由 两步都显示（已按规则实现）；② R25 商用市场沉浸声引擎套装数量放开手填（演出市场仍固定）。复核通过后才发布。
- **待用户校对**（影响功放计算准确性 / 占位值）：
  - 扬声器功率 / 最大声压级仍为参考值，需官方规格书数值
  - COL800 / CBT50 最小数量「？ 只起」、吸顶推荐数量「待定」仍是占位；V5「描述」列留空待填
  - Crown ComTech-D 参数暂参照 DCi 4|1250DA；VRX932-LAP / COL800 / CBT50 驱动类型为推断
  - SPAT Revolution Ultimate 描述「沉浸声创作软件」为行业通用叫法，待校对
  - 规则表中 22 条仍标「待确认」（数据校对类），如已认可可统一改状态
- **候选下一步**（日志中记录，需用户确认做哪个）：
  - 第 5 期：配单导出 Excel —— **已完成**（2026-12-01 正式模板 `Book1.xlsx` 接入：分组清单 D/C/B/A、标题带场景、Remark 栏去除（E:F 合并为数量列）、图片与配色保真；三条流程导出 + UI 回归验证通过；未发布）
  - 第 2 期：产品分类浏览 / 详情
- **仓库状态**：`FLUX配单系统_自定义域名申请说明.md` 与 `flux-configurator/.gitignore` 尚未提交，下次提交时一并纳入。
