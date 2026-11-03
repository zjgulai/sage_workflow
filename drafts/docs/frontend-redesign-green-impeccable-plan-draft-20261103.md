---
title: 路特星链 (Lute Starlink) 前端品牌绿色系重构与 Impeccable 五步法逐页优化方案
doc_type: architecture
module: frontend-design-system
topic: green-brand-impeccable-refactoring
status: draft
created: 2026-11-03
updated: 2026-11-03
owner: self
source: human+ai
---

# 路特星链 (Lute Starlink) 前端品牌绿色系重构与 Impeccable 逐页优化方案

## 1. 核心目标与第一性原理诊断

### 1.1 当前前端视觉系统的根本病灶（Why "一眼假"）

1. **色彩身份分裂（Color Schism）**：
   - `globals.css` 当前使用暖粉/豆沙玫瑰色（`--accent: #c25b6e`）配暖米色底（`--bg: #f7f0eb`），而 `chat/page.tsx`、`diagnostic/page.tsx`、`ecosystem-report/page.tsx`、`roadmap/page.tsx`、`login/page.tsx` 仍大量硬编码旧版亮蓝（`#1E40AF`、`#3B82F6`、`#DBEAFE`、`#0071e3`），造成全站视觉割裂。
2. **Emoji 与廉价字符充当 UI 构件（Glyph Slop）**：
   - 9 个 `error.tsx` 文件直接使用 `⚠️`（`fontSize: 48`）作为错误态主视觉；
   - `ecosystem-report/page.tsx` 使用字符 `▼` 充当折叠面板箭头；
   - `GlobalSearch.tsx` 使用 40px 的 `⌘K` 裸字符充当空状态插画；
   - 多处按钮和列表使用手写字符 `→`、`←`、`•` 代替统一 stroke 的 `lucide-react` 矢量图标。
3. **卡片套卡片（Nested Card Slop）与装饰过载**：
   - 首页 Hero 右侧：`platform-preview`（外层圆角毛玻璃大框 + 大阴影）→ `preview-window`（二层边框容器）→ `preview-body` → `workflow-panel` / `report-panel` / `routing-panel`（三层白底阴影卡片）→ `route-chip`（四层灰底色块），**四层容器嵌套**；
   - 首页 Hero 右上方：`agent-map-illustration` 用 CSS 虚线椭圆和绝对定位伪造拓扑图，既无真实数据又挤压核心视口；
   - 首页 Hero 左侧：`hero-kicker`（带 Sparkles 图标的胶囊口号条）违反 Impeccable `craft-floor` 铁律（**Kicker/eyebrow above heading is a ban**）；
   - `diagnostic` 与 `roadmap` 页面：大量卡片强行叠加 `borderLeft: "4px solid ..."` 彩色粗左边框，属于典型 AI 仪表盘套路。
4. **排版与字重通货膨胀（Typography Inflation）**：
   - 全站滥用 `font-weight: 800 / 850 / 900`；当页面所有标题、标签、数字、按钮都是粗体时，层级彻底失效；
   - 数字、评分、行列计数、入度/出度未开启 `font-variant-numeric: tabular-nums`，列表与表格纵向无法对齐；
   - 缺少等宽字体（`--font-mono`）承载 Skill slug（如 `cbec-customer-voice-analyzer`）、路由规则 ID（`CBEC_R001`）与命令行。

---

## 2. 全站 Emoji 与低质符号清零清单（Zero-Emoji Enforcement）

| 序号 | 文件路径 | 行号 | 当前问题代码 | 替换方案 |
|---|---|---|---|---|
| 1 | `src/frontend/app/[locale]/error.tsx` | L26 | `<div style={{ fontSize: 48 }}>⚠️</div>` | 替换为 `lucide-react` `<AlertOctagon size={28} strokeWidth={1.75} />` 置于受控状态徽章内 |
| 2 | `src/frontend/app/[locale]/catalog/error.tsx` | L5 | `<h3>⚠️ 页面加载失败</h3>` | 移除 `⚠️`，使用 `.error-state-panel` + `<AlertCircle size={18} />` |
| 3 | `src/frontend/app/[locale]/catalog/[name]/error.tsx` | L5 | `<h3>⚠️ 页面加载失败</h3>` | 同上 |
| 4 | `src/frontend/app/[locale]/workflows/error.tsx` | L5 | `<h3>⚠️ 页面加载失败</h3>` | 同上 |
| 5 | `src/frontend/app/[locale]/workflows/[id]/error.tsx` | L5 | `<h3>⚠️ 页面加载失败</h3>` | 同上 |
| 6 | `src/frontend/app/[locale]/graph/error.tsx` | L5 | `<h3>⚠️ 页面加载失败</h3>` | 同上 |
| 7 | `src/frontend/app/[locale]/run/error.tsx` | L5 | `<h3>⚠️ 页面加载失败</h3>` | 同上 |
| 8 | `src/frontend/app/[locale]/chat/error.tsx` | L5 | `<h3>⚠️ 页面加载失败</h3>` | 同上 |
| 9 | `src/frontend/app/[locale]/reports/[id]/error.tsx` | L5 | `<h3>⚠️ 页面加载失败</h3>` | 同上 |
| 10 | `src/frontend/app/[locale]/ecosystem-report/page.tsx` | L270 | `<span>▼</span>` | 替换为 `<ChevronDown size={16} className="chevron-icon" />` |
| 11 | `src/frontend/components/layout/GlobalSearch.tsx` | L103 | `<div style={{ fontSize: 40 }}>⌘K</div>` | 移除巨型字符，改为紧凑 `<kbd className="kbd-shortcut">Cmd + K</kbd>` |
| 12 | `chat` / `diagnostic` / `reports` / `graph` | 多处 | 文本硬编码 `→`、`←`、`&bull;` | 统一替换为 `<ArrowRight size={14} />`、`<ArrowLeft size={14} />` 与 CSS 列表标尺 |

---

## 3. 品牌绿色系设计系统规范（Lute Emerald & Obsidian Pine）

定位：**精密工业级 AI 工程控制面（Precision Botanical & Deep Emerald）**——冷峻、克制、高对比度、全绿轴单色相演进，彻底告别暖粉米色与廉价蓝紫渐变。

### 3.1 色彩 Token 矩阵（写入 `src/frontend/app/globals.css` `:root`）

```css
:root {
  /* 1. Surfaces (微冷矿物白 + 极淡青灰底，杜绝死白与暖黄) */
  --bg: #F4F7F5;                /* 页面主背景：矿物雾绿白 */
  --surface-page: #EBF1ED;      /* 次级画布/槽位背景 */
  --panel: #FFFFFF;             /* 一级容器表面 */
  --panel-2: #EEF3F0;           /* 柔和内嵌区/表头/代码块底色 */
  --panel-deep: #0B1914;        /* 深林黑绿（用于重点对比面板/终端态） */

  /* 2. Ink & Typography (森林碳黑墨水阶梯，禁止纯灰 #86868b) */
  --ink: #0B1914;               /* 主标题与正文：深松碳黑 (对比度 > 15:1) */
  --ink-2: #263B32;             /* 次级正文：深苔绿灰 */
  --muted: #526B60;             /* 辅助说明/元数据：灰调松针绿 (对比度 > 5.2:1) */

  /* 3. Hairlines & Borders (1px 极细冷绿结构线，取代糊状阴影) */
  --line: rgba(11, 25, 20, 0.09);
  --line-strong: rgba(11, 25, 20, 0.16);

  /* 4. Brand Green Scale (主品牌绿：星链深翡翠) */
  --accent: #0D6E4F;            /* Primary Brand：深翡翠绿 */
  --accent-dark: #084C36;       /* Hover / Active 态：墨绿 */
  --accent-bright: #10B981;     /* 高亮指示灯/暗底强调色 */
  --accent-light: rgba(13, 110, 79, 0.09);
  --accent-soft: rgba(13, 110, 79, 0.05);
  --accent-ring: rgba(13, 110, 79, 0.24);
  --accent2: #0B1914;

  /* 5. Semantic & Status Tokens (与绿色主轴协调的语义色) */
  --signal-green: #059669;
  --route-cyan: #0D9488;        /* 路由/拓扑：青绿 Teal */
  --brass-gold: #B45309;        /* 警告/Hold：琥珀铜 */
  --customs-red: #DC2626;       /* 阻断/No-Go/Error */
  --storm-gray: #4B6358;

  /* 6. Phase & Badge Surfaces */
  --phase-1: #0D6E4F;
  --phase-1-bg: #E6F4EE;
  --phase-2: #0F766E;
  --phase-2-bg: #CCFBF1;
  --phase-3: #4B6358;
  --phase-3-bg: #EEF3F0;

  --tag-bg: #EAF0EC;
  --tag-ink: #1E352B;

  /* 7. Navigation Tokens */
  --nav-bg: rgba(244, 247, 245, 0.88);
  --nav-text: #526B60;
  --nav-text-hover: #0B1914;
  --nav-active-bg: rgba(13, 110, 79, 0.10);
  --nav-active-text: #084C36;
  --nav-highlight: #0D6E4F;

  /* 8. Elevation (克制的物理偏移阴影，消除大范围脏雾) */
  --shadow-sm: 0 1px 2px rgba(11, 25, 20, 0.04), 0 4px 12px rgba(11, 25, 20, 0.03);
  --shadow-md: 0 4px 16px rgba(11, 25, 20, 0.06);
  --shadow-lg: 0 12px 36px rgba(11, 25, 20, 0.10);
}
```

### 3.2 业务域色板收敛（`src/frontend/lib/constants.ts`）

将原本杂乱的彩虹七色收敛为**同源绿青色阶 + 少量低饱和矿物色**，保证 D3 图谱、饼图、柱状图与卡片徽章在同一视觉世界内：

```ts
export const DOMAIN_COLORS: Record<string, string> = {
  '跨境电商': '#0D6E4F', // 核心域：深翡翠绿
  '知识工程': '#0F766E', // 深青绿 Teal
  'Skill管理': '#15803D', // 森林绿
  '数据分析': '#0E7490', // 蓝绿 Cyan-Green
  '数据洞察': '#4D7C0F', // 苔藓绿 Olive-Green
  '文档处理': '#B45309', // 琥珀铜
  '开发工具': '#4B6358', // 矿物松灰
};
```

---

## 4. Impeccable 五大核心能力全局落地准则

### 4.1 `/impeccable typeset` — 字体、层级与数字纪律
- **三字体分工**：
  - `--font-sans`：`-apple-system, BlinkMacSystemFont, "Inter", "PingFang SC", "Noto Sans SC", sans-serif`
  - `--font-mono`：`"JetBrains Mono", "SF Mono", Menlo, Consolas, monospace`（专用于 Skill 英文名 `cbec-*`、Route ID `CBEC_R001`、版本号 `v1.1.0`、命令行与 JSON 输出）
- **字重降噪**：
  - 废除全站泛滥的 `font-weight: 900`；
  - 页面主标题 `h1` 用 `700`，卡片标题 `h3/h4` 用 `600`，正文 `400`，按钮/标签 `500-600`。
- **数字与排版细节**：
  - 所有 `.stat-card .val`、`.proof-value`、表格数值、分页器、评分徽章统一声明 `font-variant-numeric: tabular-nums`；
  - 标题统一 `text-wrap: balance`，正文段落 `text-wrap: pretty`，正文行宽严格控制在 `60ch–72ch`。

### 4.2 `/impeccable layout` — 间距、网格与空间节奏
- **4px 基准间距阶梯**：统一收敛至 `4 / 8 / 12 / 16 / 24 / 32 / 48 / 64px`；
- **圆角克制化**：废除 `28px / 30px / 32px` 的臃肿玩具感大圆角，统一收敛为：
  - 小徽章/Tag：`--r-sm: 4px`
  - 输入框/按钮/内嵌块：`--r-md: 6px`、`--r-lg: 8px`
  - 一级卡片/面板：`--r-xl: 12px`
  - 重点大容器：`--r-2xl: 16px`
- **视口预算**：每个页面首屏最多 **2 个视觉组件组**，留白占比 ≥ 25%。

### 4.3 `/impeccable distill` — 砍掉多余容器、重复说明与视觉噪音
- **严禁卡片套卡片（Zero Nested Cards）**：容器内部的子项一律使用**1px 分割线（Hairline Divider）**或**间距分组（Proximity）**，不再给子项套带边框和阴影的卡片。
- **砍掉冗余说明**：
  - 删掉所有标题上方的胶囊口号（Kicker）；
  - 删掉卡片内同时出现的重复标签（如标题下已经写了业务域，底部又重复放业务域 Tag）；
  - 删掉页面顶部大段重复解释“什么是路特星链”的套话，保留一行精准操作导语。

### 4.4 `/impeccable critique` — 逐页启发式打分与病灶定位
- 对每个页面按 **视觉层级、信息密度、交互直觉、AI 套路残留** 四维打分（当前均分 54/100 → 目标 ≥ 90/100），定位 P0/P1 缺陷。

### 4.5 `/impeccable polish` — 上线前交互与浏览器表面打磨
- 定制浏览器原生表面：`::selection`（翡翠绿浅底）、`:focus-visible`（`2px solid var(--accent)`）、自定义滚动条；
- 消除所有 React `onMouseEnter/onMouseLeave` 内联样式 hack，全部收敛为 CSS `:hover` / `:focus-visible` 状态机。

---

## 5. 全部 12 个页面 + 全局壳层逐页重构优化方案

### 5.0 全局壳层：`Topbar.tsx` + `GlobalSearch.tsx` + `Sidebar.tsx` + `error.tsx`
- **Critique 诊断（58/100）**：
  - `Topbar` 的 `.brand-mark` 使用了粉红渐变 `#d17285` 和粉色发光阴影，且用 `<Sparkles>`（AI 泛滥第一图标）做品牌 Logo；
  - `Topbar` 桌面端硬编码只显示 6 个导航项，隐藏了 `/diagnostic`、`/roadmap`、`/ecosystem-report`、`/market`，导致用户找不到核心治理页；
  - `Sidebar.tsx` 已成孤儿组件（`--sidebar-w: 0px`，`AppShell` 未挂载）；
  - `GlobalSearch.tsx` 全部使用内联样式，空状态用 40px `⌘K` 字符。
- **重构动作**：
  - **Distill**：将品牌图标从 `<Sparkles>` 更换为代表星链拓扑的 `<Waypoints>` 或定制几何 SVG，背景改为深翡翠绿 `#0D6E4F` 纯色块 + 1px 内高光；
  - **Layout**：Topbar 导航分为“核心工作区（广场 / 连廊 / 对话 / 执行 / 图谱）”与“治理洞察下拉或紧凑入口（诊断 / 报告 / 路线图 / 市场）”，搜索框支持点击直接唤起 `Cmd+K` 全局搜索；
  - **Polish**：重写 `GlobalSearch.tsx` 为 CSS 类驱动的命令面板（Command Palette），清除所有 `error.tsx` 中的 `⚠️` Emoji。

---

### 5.1 首页（`/` — `src/frontend/app/[locale]/page.tsx`）
- **Critique 诊断（48/100 — 重灾区）**：
  - **AI 套路大满贯**：`hero-kicker`（Sparkles + 胶囊标语）、`agent-map-illustration`（无意义的绝对定位伪拓扑环）、`platform-preview`（四层卡片套卡片）、`capability-bento`（第 1 张粉色渐变、第 3 张黑底、第 5 张暖黄渐变的拼盘 Bento Grid）。
  - `FALLBACK_DOMAINS` 硬编码 `#c25b6e` 粉红色；每个业务域卡片底部显示毫无意义的“可见样例: 1”。
- **重构动作**：
  - **Distill（大刀阔斧砍冗余）**：
    1. 删除 `.hero-kicker` 胶囊条；
    2. 删除 `.agent-map-illustration` 伪造圆环装饰图；
    3. 将右侧四层嵌套的 `.platform-preview` 拍平为单一的**“实时治理与执行控制面终端卡（1 层容器 + 3 行流式步骤 + 底部真实指标条）”**；
    4. 删除 Bento 卡片中无意义的“可见样例”指标和花哨渐变背景。
  - **Layout & Typeset**：
    - 首屏左文右台（5:7 比例），左侧大标题 `font-weight: 700` + 3 个 `tabular-nums` 核心规模数字（采用顶边线对齐，不套小卡片）；
    - 第二屏将“典型业务场景 + 三步闭环”合成为一张横贯式流程带（Pipeline Strip）；
    - 第三屏“四大核心入口”采用 4 列等高无阴影结构网格（1px 边框 + Hover 翡翠绿顶线高亮）；
    - 第四屏“7 大业务域能力矩阵”改为规整的工业级数据目录表/网格，显示真实域名称、Hub 编排器（等宽字体）与 Skill 数量。

---

### 5.2 星链广场（`/catalog` — `src/frontend/app/[locale]/catalog/page.tsx`）
- **Critique 诊断（62/100）**：
  - `iconColor` 硬编码 `#7C3AED`（刺眼亮紫）；
  - 每张 `.skill-card` 既有左上角 2 字母彩色方块，又有 2 个 Tag、描述、`meta` 行、`footer` 行（5 层信息堆叠），视觉琐碎；
  - Hub 编排器卡片使用高饱和背景色块，与下方 Skill 列表割裂。
- **重构动作**：
  - **Distill**：
    - 移除 Skill 卡片左上角无意义的 2 字母彩色大方块（`skill.name.slice(0,2)`），改为顶部一栏紧凑的领域色点（8px dot）+ 业务域标签 + 复杂度标签；
    - 卡片标题直接使用 `--font-mono` 显示 `skill.name`，提升技术资产辨识度；
  - **Layout**：
    - 筛选栏 `.catalog-filter-shell` 去除阴影，改为与列表同宽的顶置工具条；
    - Hub 编排器区改为紧凑的横排高亮条（深松黑绿底 `--panel-deep` 或翡翠绿细框），一眼区分“编排器（Hub）”与“执行单元（Skill）”。

---

### 5.3 Skill 详情页（`/catalog/[name]` — `src/frontend/app/[locale]/catalog/[name]/page.tsx`）
- **Critique 诊断（64/100）**：
  - 业务域、技术类型、复杂度在 `.skill-detail-hero` 的 `.detail-meta` 里出现一次，紧接着在下方 `.skill-kpi-row` 的 4 张卡片里**完全重复出现第二次**；
  - `.skill-io-section` 内部套了 `.skill-io-grid div`（卡片套色块）。
- **重构动作**：
  - **Distill**：
    - **砍掉重复的 `.skill-kpi-row` 四宫格卡片**，将业务域、技术类型、复杂度、关联数、原生兼容数直接整合进 Hero 底部的单行元数据规格条（Spec Strip）；
  - **Layout & Typeset**：
    - 主体采用左宽右窄（2:1）技术规格书布局：左侧承载“能力说明、业务场景、输入/输出契约（上下分割线对照，不套小盒子）”，右侧固定承载“快速调用指引 + 兼容性矩阵 + 依赖信息”；
    - `skill.name` 及关联 Skill ID 全部应用 `--font-mono`。

---

### 5.4 业务连廊列表页（`/workflows` — `src/frontend/app/[locale]/workflows/page.tsx`）
- **Critique 诊断（65/100）**：
  - 卡片底部的 `.wc-path` 用普通文本拼接 `→`，换行时箭头悬空，且未体现节点的先后序列感。
- **重构动作**：
  - **Layout & Typeset**：
    - 2×2 网格升级为高信息密度的“标准决策链路卡”：顶部显示领域バッジ与路由数，中部清晰展示链路名称与业务目标，底部用 `--font-mono` 渲染带序号的步骤胶囊链（`01 skill-a` → `02 skill-b`）；
    - 统一使用品牌绿/青色系语义色，消除后端返回颜色中的突兀杂色。

---

### 5.5 业务连廊详情页（`/workflows/[id]` — `src/frontend/app/[locale]/workflows/[id]/page.tsx`）
- **Critique 诊断（56/100）**：
  - **严重重复**：`.workflow-path-section` 画了一遍所有节点的横向卡片，紧接着下方 `.detail-grid` 的“节点详情”列表又把完全相同的 `skillName / role / domain` 纵向列了一遍！
- **重构动作**：
  - **Distill**：
    - **删除重复的横向/纵向双列表**，合并为单一的**“主链路拓扑时间轴（Interactive Step Pipeline）”**——每个节点既展示序号、Skill 名称（Mono 字体）、角色定位、复杂度，又可直接点击跳转详情；
  - **Layout**：
    - 右侧并列展示“路由规则表（`route_rule_ids`，等宽字体徽章）”与“一键带入执行工作台”主行动区。

---

### 5.6 链上对话页（`/chat` — `src/frontend/app/[locale]/chat/page.tsx`）
- **Critique 诊断（45/100 — 内联样式重灾区）**：
  - 全文件 **30+ 处内联 `style={{...}}`** 和 `onMouseEnter/onMouseLeave` DOM 样式直接篡改；
  - 硬编码 `#DBEAFE`、`rgba(30,64,175,0.2)` 旧版蓝色，与全站主题完全脱节；
  - 消息头像使用简陋的 `S`、`U`、`A` 单字母方块；
  - 当 `needs_clarification` 为真时，居然用 `color: var(--customs-red)`（报错红）渲染正常的意图追问文本！
- **重构动作**：
  - **Distill & Polish**：
    - **清零全部内联 style 与 JS hover 事件**，抽离为标准 CSS 类（`.chat-shell`、`.chat-msg`、`.chat-bubble`、`.chat-skill-item`）；
    - 将 `needs_clarification` 追问文本从报错红改为温和的深松墨色 + 翡翠绿引导边框；
    - 推荐的候选 Skill 列表不再渲染厚重卡片，改为紧凑的单行可交互命令条（左侧 Mono Skill 名 + 中部一句话说明 + 右侧“详情 / 执行”轻量按钮）。

---

### 5.7 执行工作台（`/run` — `src/frontend/app/[locale]/run/page.tsx`）
- **Critique 诊断（55/100）**：
  - `.run-progress-shell` 同时放了 `Step X` 标签、文字标题、百分比、一条横贯进度条 `run-progress-bar`，以及下面一套带圆圈数字和连接线的 `StepIndicator`——**同一个 4 步进度在同一个盒子里重复表达了 3 次**；
  - 代码底部先渲染 `Step 4: 执行结果 (jobResults)`，下面又渲染一个标题为 `Step 4: 执行状态` 的区块（两个 Step 4 且顺序颠倒）。
- **重构动作**：
  - **Distill**：
    - 砍掉 `.run-progress-shell` 中冗余的百分比进度条，只保留一行干净利落的四步水平向导条（`01 创建工作区` — `02 上传数据` — `03 选择链路` — `04 执行与报告`）；
    - 合并底部的“执行状态”与“节点执行结果（Job Results）”为同一个 `04 执行监控与产出` 面板，状态栏在上、节点输出明细在下。
  - **Polish**：
    - 清除全部内联样式，JSON 输出预览区采用深林黑绿终端配色（`--panel-deep` + 浅绿等宽字）。

---

### 5.8 裁决报告详情页（`/reports/[id]` — `src/frontend/app/[locale]/reports/[id]/page.tsx`）
- **Critique 诊断（60/100）**：
  - 标题中英文混杂（页面主标题中文，模块标题硬编码英文 `Action Queue`、`Evidence`、`Next Recommendations`）；
  - `ScoreBadge` 与 `VERDICT_LABEL` 左右分散在空旷的大框里，缺乏高管简报（Executive Briefing）的权威感；
  - 返回链接手写 `← 返回执行工作台`，推荐列表手写 `&bull;`。
- **重构动作**：
  - **Typeset & Layout**：
    - 统一中文化专业术语：`执行裁决 (Executive Verdict)`、`行动队列 (Action Queue)`、`支撑证据链 (Evidence Ledger)`、`后续行动建议 (Next Recommendations)`；
    - 顶部设计为权威的**“裁决印章横幅（Verdict Banner）”**：左侧 GO（翡翠绿 `#059669`）/ HOLD（琥珀铜 `#B45309`）/ NO-GO（朱红 `#DC2626`）高对比度铭牌 + `tabular-nums` 综合评分，右侧直接放置“下载 PDF 报告 / 打印”主操作按钮（无需滚到页面最底部才能下载）。

---

### 5.9 知识图谱页（`/graph` — `src/frontend/app/[locale]/graph/page.tsx`）
- **Critique 诊断（63/100）**：
  - 顶部 stacked 了三行工具栏（操作按钮行 + 领域 Pill 行 + 搜索框行），挤占画布高度；
  - D3 节点硬编码 `#D4AF37`（俗气的亮黄土金）作为 Hub 边框，固定节点用 `--accent, #0071e3` 蓝色文字 `PIN`；
  - 右侧详情面板和右键菜单全部使用内联样式。
- **重构动作**：
  - **Distill & Layout**：
    - **三行工具栏合并为单行紧凑控制条（Control Bar）**：左侧搜索框 + 领域筛选胶囊，右侧节点/边计数 + 重置/导出图标按钮，释放 60px+ 垂直画布空间；
  - **Colorize & Polish**：
    - Hub 节点外环改为高辨识度的亮翡翠色（`#10B981`）双层环，画布背景增加极淡的 24px 工程点阵网格（Dot Matrix），右键菜单与右侧详情抽屉全部转入 CSS 类控制。

---

### 5.10 诊断中心页（`/diagnostic` — `src/frontend/app/[locale]/diagnostic/page.tsx`）
- **Critique 诊断（50/100）**：
  - 顶部 4 张 `stat-card` 已经展示了“样例问题数: 0”，紧接着第二行又画了 3 张带 `borderLeft: 4px solid` 的大卡片展示“样例 Error: 0 / Warning: 12 / Info: 11”，不仅上下数据逻辑冲突，而且粗左边框是典型 AI 模板套路；
  - Recharts `Radar` 硬编码 `stroke="#1E40AF" fill="#1E40AF"`（深蓝色）；
  - 底部评分分布条用 3 个粗糙的色块拼接，`flex: 0.1` 导致 `< 70: 1` 文字溢出挤压。
- **重构动作**：
  - **Distill**：
    - **砍掉第二行 3 张粗左边框卡片**，将 Error / Warning / Info 分布整合进顶部 4 栏核心健康度指标带；
    - 修正评分分布条：使用带图例的比例尺条（Segmented Meter Bar），文字置于条外图例中，彻底杜绝小比例色块文字溢出。
  - **Colorize**：
    - 雷达图改为品牌深翡翠绿（`stroke="#0D6E4F" fill="#0D6E4F" fillOpacity={0.18}`），网格线改为 `rgba(11,25,20,0.1)`。

---

### 5.11 星链路线图页（`/roadmap` — `src/frontend/app/[locale]/roadmap/page.tsx`）
- **Critique 诊断（52/100）**：
  - 三个 Phase 卡片全部使用 `borderLeft: "4px solid ..."`；
  - `coverageColor` 热力矩阵硬编码全套蓝色色阶（`#EFF6FF` → `#1E40AF`），与全站绿色品牌格格不入；
  - 页面底部又放了一排与首页、生态报告完全重复的 `81 总 Skills / 7 业务域` 统计卡片。
- **重构动作**：
  - **Colorize & Layout**：
    - 能力覆盖矩阵（Coverage Heatmap）全面切换为**翡翠绿单色阶（Emerald Monochrome Scale）**：
      - `0`: `#F4F7F5`
      - `1`: `#E6F4EE`
      - `2`: `#C2E5D6`
      - `3`: `#86CCB0`
      - `4`: `#3FA67E`
      - `5`: `#14805A`
      - `6+`: `#084C36`（白字）
    - 三个阶段（Phase 1 / 2 / 3）从上下堆叠的粗左边框盒子改为**三列并排的里程碑演进看板（3-Column Milestone Board）**，一屏看清过去、现在与未来；
  - **Distill**：移除底部重复的 4 张统计卡片，将覆盖率摘要直接作为矩阵右上角副标题。

---

### 5.12 生态报告页（`/ecosystem-report` — `src/frontend/app/[locale]/ecosystem-report/page.tsx`）
- **Critique 诊断（56/100）**：
  - 柱状图硬编码 `fill="#1E40AF"`，饼图硬编码 `COMPLEXITY_COLORS` 蓝色阶（`#93C5FD / #3B82F6 / #1E40AF`）；
  - 领域深度折叠面板使用裸字符 `▼`。
- **重构动作**：
  - **Colorize & Polish**：
    - 柱状图切换为 `#0D6E4F`（深翡翠绿），饼图复杂度色阶切换为 `#86CCB0`（轻量）、`#14805A`（标准）、`#084C36`（复杂）；
    - `▼` 替换为 `<ChevronDown size={16} />`；
    - 改进建议列表去除卡片套色块，改为清晰的左对齐诊断条目。

---

### 5.13 Skill 市场页（`/market`）与 登录页（`/login`）
- **Critique 诊断（58/100）**：
  - `/login` 页面底部包含 145 行 `<style>` 内联样式块，且硬编码了蓝色渐变 Logo（`linear-gradient(145deg, #1f4fd8, #0071e3)`）和蓝色背景光晕（`rgba(0,113,227,0.12)`），还使用了 `<Sparkles>`；
  - `/market` 页面星级评分与下载量排版松散。
- **重构动作**：
  - **Polish & Extract**：
    - 将 `/login` 的样式抽入 `globals.css`，Logo 与光晕全面切换为深翡翠绿品牌视觉，替换 `<Sparkles>` 为 `<Waypoints>`；
    - `/market` 卡片与 `/catalog` 共享统一的技术规格卡结构，版本号与作者使用 `--font-mono`。

---

## 6. 全产品架构全景图关系梳理

架构全景图已通过 `@rokoai/arch-diagram` 引擎建模并通过零误差布局校验（`0 layout issues`）：
- **交互式 HTML**：`assets/diagrams/architecture-lute-starlink-panorama-stable.html`
- **高清 2x PNG**：`assets/diagrams/architecture-lute-starlink-panorama-stable.png`
- **可编辑 Mermaid**：`assets/diagrams/architecture-lute-starlink-panorama-stable.md`
- **架构源定义**：`assets/diagrams/architecture-lute-starlink-panorama-stable.spec.json`
