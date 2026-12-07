---
name: chart-gen
version: 2.5.1
description: "从JSON数据生成高质量PNG/SVG图表图片，支持折线图、柱状图、面积图、散点图、K线图、饼图/环形图、热力图、多系列图和堆叠图等多种类型。适用于快速可视化数据、生成报告图表、绘制趋势变化等场景。当用户请求“生成图表”、“画个趋势图”、“做个柱状图”、“可视化这些数据”，或提供具体数据并要求“做成图表图片”、“导出为PNG”时触发。何时不适用：需要交互式前端 DOM 组件渲染、纯文本 ASCII 图表、或大数据集实时流计算分析的场景，请勿调用本技能。"
complexity: medium
compatibility:
  runtime: nodejs
  min_version: ">=18.0.0"
  dependencies:
    - sharp
    - vega
    - vega-lite
license: MIT
author: "Cluka-399"
provides:
  - capability: chart-generation
    methods: [lineChart, barChart, areaChart, pieChart, candlestickChart, heatmap]
---

# 图表图片生成器

使用 Vega-Lite 从数据生成 PNG 图表图片，非常适合无界面的服务器环境。

## 为什么选择这个 Skill？

**专为 Fly.io / VPS / Docker 部署而设计：**
- ✅ **无需原生编译** - 使用 Sharp 预编译二进制文件（不像 `canvas` 需要构建工具）
- ✅ **无需 Puppeteer/浏览器** - 纯 Node.js 实现，无需下载 Chrome，无需无头浏览器开销
- ✅ **轻量级** - 总依赖约 15MB，而基于 Puppeteer 的方案需要 400MB+
- ✅ **冷启动快** - 无需等待浏览器启动，图表生成耗时 <500ms
- ✅ **支持离线** - 无需任何外部 API 调用（不像 QuickChart.io）

## 安装（仅需一次）

以下所有命令均在技能根目录（本包根目录）下执行。首次使用时安装依赖：

```bash
cd scripts && npm install
```

## 快速上手

```bash
node scripts/chart.mjs \
  --type line \
  --data '[{"x":"10:00","y":25},{"x":"10:30","y":27},{"x":"11:00","y":31}]' \
  --title "Price Over Time" \
  --output chart.png
```

## 标准作业流程（SOP）

### 1. 接收需求与数据校验

- 解析用户提供的数据，确认是合法 JSON 数组（或 `key:val,...` 简写）。解析失败时指出具体错误，不要猜测数据内容。
- 校验字段与图表类型匹配：折线/柱状/面积需 `x` + `y`；饼图/环形需分类字段和数值字段；K 线需 OHLC 四个字段；热力图需 x、y 和数值字段。
- 字段缺失时先向用户确认，或用 `--x-field` / `--y-field` 等选项显式映射，不要静默跳过缺字段的行。

### 2. 环境前置检查

- 运行 `node scripts/check-env.mjs` 做前置检查（校验 Node >= 18 与 `sharp`/`vega`/`vega-lite` 依赖是否可解析）；退出码非 0 时按提示修复后再继续。
- 确认依赖已安装；若 `scripts/node_modules` 缺失或报 `Cannot find module`，在技能根目录执行 `cd scripts && npm install`。
- 若 `sharp` 安装失败（平台二进制问题），改用 `--svg` 输出纯 SVG，并在回复中说明降级原因。

### 3. 选择图表类型与参数

- 按数据关系选型：时间趋势用 line/area，分类对比用 bar，占比用 pie/donut，金融 OHLC 用 candlestick，二维密度用 heatmap。
- 先定核心参数（`--type`、`--data`、`--title`、`--width`/`--height`、`--dark`、`--svg`）；更细的选项查阅 [references/cli-options.md](references/cli-options.md)。
- 进阶用法（双 Y 轴、事件标注、时间轴、格式化、自定义 spec）参考 [references/advanced-examples.md](references/advanced-examples.md)。

### 4. 执行渲染与交付

- 在技能根目录执行 `node scripts/chart.mjs ...`，输出路径使用操作系统临时目录（`$TMPDIR/chart.png`，无则 `/tmp/chart.png`）。
- 渲染成功后确认输出文件存在且非空，再把图片发送给用户（见下文"务必发送图片"）。
- 交付时附一句结论（趋势、峰值或异常点），不要只给图片。

## 图表类型

### 折线图（默认）
```bash
node scripts/chart.mjs --type line --data '[{"x":"A","y":10},{"x":"B","y":15}]' --output line.png
```

### 柱状图
```bash
node scripts/chart.mjs --type bar --data '[{"x":"A","y":10},{"x":"B","y":15}]' --output bar.png
```

### 面积图
```bash
node scripts/chart.mjs --type area --data '[{"x":"A","y":10},{"x":"B","y":15}]' --output area.png
```

### 饼图 / 环形图
```bash
# 饼图
node scripts/chart.mjs --type pie --data '[{"category":"A","value":30},{"category":"B","value":70}]' \
  --category-field category --y-field value --output pie.png

# 环形图（中间有空洞）
node scripts/chart.mjs --type donut --data '[{"category":"A","value":30},{"category":"B","value":70}]' \
  --category-field category --y-field value --output donut.png
```

### 其他类型

- **K 线图（OHLC）**、**热力图**、**多系列折线图**、**堆叠柱状图**、**成交量叠加（双 Y 轴）**、**迷你图（sparkline）**：完整命令示例见 [references/advanced-examples.md](references/advanced-examples.md)。

## 核心参数

| 选项 | 说明 | 默认值 |
|--------|-------------|---------|
| `--type` | 图表类型：line, bar, area, point, pie, donut, candlestick, heatmap | line |
| `--data` | JSON 数据数组，或简写 `key:val,...`，或从 stdin 读取 | - |
| `--output` | 输出文件路径 | chart.png |
| `--title` | 图表标题 | - |
| `--width` / `--height` | 宽高（像素） | 600 / 300 |
| `--dark` | 暗色主题 | false |
| `--svg` | 输出 SVG 格式（而非 PNG） | false |

完整选项参考（坐标轴、视觉、警报/监控、多系列/堆叠、双 Y 轴、K 线、饼图/环形、热力图、格式化、标注）：[references/cli-options.md](references/cli-options.md)。

## 错误处理与排查

| 症状 | 可能原因 | 处理方式 |
|------|----------|----------|
| `Cannot find module 'sharp'` / `'vega'` | 未安装依赖 | 在技能根目录执行 `cd scripts && npm install` |
| `sharp` 安装或加载失败 | 目标平台缺少预编译二进制 | 改用 `--svg` 输出并说明降级原因，或安装带原生构建工具的环境 |
| `Unexpected token ... in JSON` | `--data` 不是合法 JSON | 检查引号转义；改用简写 `key:val,...` 或 stdin 管道传入 |
| 图表空白或缺少数据 | 字段名不匹配 | 用 `--x-field` / `--y-field` 显式指定字段，并核对字段大小写 |
| `Unsupported chart type` | `--type` 拼写错误 | 使用 line / bar / area / point / pie / donut / candlestick / heatmap |
| 文字或标注显示异常 | 系统缺少字体 | 安装系统字体，或减少图表内的文字标注 |
| 输出文件不存在 | `--output` 的父目录不存在 | 先创建父目录；默认使用操作系统临时目录 |

## 进阶用法

警报风格图表、时间线标注、时间类型 X 轴、Y 轴格式化、图表副标题、主题选择、管道传入数据与自定义 Vega-Lite spec 的完整示例：[references/advanced-examples.md](references/advanced-examples.md)。

## ⚠️ 重要：务必发送图片！

生成图表后，**务必将图片发送回用户的频道**。
不要只是保存到文件然后描述它——图表的意义在于可视化呈现。

```bash
# 1. 生成图表
node scripts/chart.mjs --type line --data '...' --output "${TMPDIR:-/tmp}/my-chart.png"

# 2. 发送图片！使用 message 工具的 filePath 参数：
#    action=send, target=<channel_id>, filePath=<上一步生成的图片路径>
```

**小贴士：**
- 输出到操作系统临时目录（`$TMPDIR`，无则 `/tmp`）；需要持久保存时由用户指定输出路径
- 使用 `action=send` 配合 `filePath`——`thread-reply` 不支持文件附件
- 在消息文本中附上简短说明
- 在 20:00-07:00 之间自动使用 `--dark`

---
*更新于：2026-02-04 - 新增 --y-format（percent/dollar/compact/decimal4）和 --subtitle 选项*
