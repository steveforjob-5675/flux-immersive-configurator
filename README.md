# FLUX 沉浸声系统 · 智能配单程序

Harman 专业应用工程师使用的阶段性项目配单工具。按「场景 → 扬声器 → 功放 → 信号路由 → 沉浸声引擎」六步递进选型，前序选择自动过滤后续可选产品，并根据规则自动计算功放模式、数量与路由设备数量。

## 目录结构

```
.
├── FLUX沉浸声_第0期数据与规则模板_V5.xlsx   # 数据与规则模板（当前生效版本，Excel 格式）
├── FLUX配单系统_单文件版.html               # 可双击直接打开的单文件网页（离线可用）
├── flux-configurator/                       # 网页项目源码（React + Vite + TypeScript）
│   ├── src/
│   │   ├── data/dataset.json                # 由 Excel 模板抽取的数据
│   │   ├── engine/matching.ts               # 匹配与自动计算规则引擎
│   │   └── App.tsx / components/            # 界面
│   ├── scripts/extract_data.py              # 从 Excel 抽取数据生成 dataset.json
│   ├── scripts/make_standalone.py           # 打包生成单文件 HTML
│   └── dist/                                # 构建产物（用于线上部署）
└── notes.txt                                # 原始配单流程需求
```

## 六步配单流程

1. **应用场景**：镜框式舞台 / 开放式舞台
2. **主扩全频扬声器**：按场景过滤，带最小数量、功率、最大声压级
3. **超低频扬声器**：与全频强制绑定，推荐数量可手动改
4. **功率放大器**：无源扬声器才需选择；自动试算单通道/桥接双模式，都满足优先单通道，2Ω 禁止桥接
5. **信号路由**：含至少一只扬声器时触发；套装形式，输出卡/BOB2 数量按规则自动计算
6. **沉浸声核心引擎**：三套方案互斥，套装内数量固定

## 本地使用

- **最简单**：双击 `FLUX配单系统_单文件版.html`，浏览器直接打开，无需联网或安装。
- **开发模式**：
  ```bash
  cd flux-configurator
  npm install --cache ./.npm-cache
  npm run dev
  ```

## 数据更新

数据与规则统一维护在 Excel 模板 `FLUX沉浸声_第0期数据与规则模板_V5.xlsx` 中。修改模板后运行：

```bash
cd flux-configurator
python3 scripts/extract_data.py          # 重新生成 dataset.json
npm run build                            # 重新构建 dist
python3 scripts/make_standalone.py       # 重新生成单文件 HTML
```

## 在线访问

网页已通过 GitHub Pages 发布，同时也可通过 WorkBuddy 分享链接访问。规则与数据可继续在 Excel 模板中维护，改完按上面流程重新生成即可。
