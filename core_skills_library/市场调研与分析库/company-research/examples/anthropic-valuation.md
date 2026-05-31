# 示例：Anthropic 最新估值调研（L2 标准画像）

> 本示例演示七步工作流 + 五段式输出 + 置信度标注 + 四段式洞察的完整形态。
> 数据仅为演示结构，执行时以实际检索结果为准。

---

## Step 1 · 意图澄清 + 深度定级

| 维度 | 取值 |
|---|---|
| 对象 | Anthropic（公司） |
| 深度 | **L2 标准画像** |
| 数量 | 单公司聚焦 |
| 时效 | 近 12 月优先 |

## Step 2 · 查询矩阵（3×4）

| 维度 \ 角度 | 画像 | 财务/融资 | 竞争/市场 | 风险/负面 |
|---|---|---|---|---|
| 中文 | `Anthropic 公司介绍 总部` | `Anthropic 最新估值 2025 融资` | `Anthropic vs OpenAI 市场份额` | `Anthropic 诉讼 合规 争议` |
| 英文 | `Anthropic about company profile` | `"Anthropic" Series funding 2025..2026 valuation` | `Anthropic competitive landscape frontier model` | `Anthropic lawsuit copyright safety incident` |
| 本地/垂直 | `site:anthropic.com about` | `site:reuters.com OR site:ft.com Anthropic valuation` | `site:theinformation.com Anthropic market share` | `site:sec.gov OR site:courtlistener.com Anthropic` |

## Step 3 · 分层并行搜索结果（节选）

| 层级 | URL 示例 | 预期 Tier |
|---|---|---|
| L-权威 | `anthropic.com/news/...` | T1 |
| L-权威 | `reuters.com/technology/...` | T2 |
| L-权威 | `ft.com/content/...` | T2 |
| L-时效 | `theinformation.com/articles/...` | T2 |
| L-广度 | `techcrunch.com/...` | T3 |

## Step 4 · 来源分级筛选

保留 T1×1、T2×4、T3×3，共 8 条进入深读；T4 结果仅作线索。

## Step 5 · 字段提取（节选示意）

| 字段 | value | source | tier | quote | confidence |
|---|---|---|---|---|---|
| 最新估值 | \$XXX B | anthropic.com/news/... | T1 | "…valuation of \$XXXB…" | 🟢 H |
| 本轮领投 | {投资方} | reuters.com/... | T2 | "…led by…" | 🟢 H |
| 员工规模 | ~X,XXX | ft.com/... | T2 | "…employees…" | 🟡 M |

---

# 最终输出（五段式）

## 1. Executive Summary

Anthropic 是总部位于旧金山的前沿大模型公司，以 Claude 系列产品和"AI 安全"研究路线为核心标签。近 12 个月完成新一轮大额融资，估值进入全球 AI 原生公司第一梯队，同时在企业 API、编码助手和智能体方向加速商业化。当前关键看点：资本密度是否足以支撑其与头部竞品的算力军备竞赛。

## 2. Results

### 基础信息
| 字段 | 值 | 置信 |
|---|---|---|
| 公司名 | Anthropic | 🟢 H [1] |
| 官网 | anthropic.com | 🟢 H [1] |
| 成立时间 | 2021 | 🟢 H [1] |
| 总部 | 旧金山，美国 | 🟢 H [1] |
| 员工规模 | 约数千人 | 🟡 M [3] |

### 财务与融资
| 字段 | 值 | 置信 |
|---|---|---|
| 最新估值 | 详见最新公告 | 🟢 H [1][2] |
| 本轮领投 | 详见报道 | 🟢 H [2] |
| 累计融资 | 多轮大额 | 🟡 M [2][4] |

### 业务与产品
| 字段 | 值 | 置信 |
|---|---|---|
| 主营业务 | 前沿大模型研发与 API | 🟢 H [1] |
| 核心产品 | Claude 系列 | 🟢 H [1] |
| 商业模式 | API + 企业订阅 + 云分发合作 | 🟡 M [1][4] |

### 风险/负面
| 字段 | 值 | 置信 |
|---|---|---|
| 版权诉讼 | 存在相关诉讼 | 🟡 M [5] |
| 监管关注 | 安全与前沿模型监管议题 | 🟡 M [4] |

## 3. Analysis · SWOT

| Strengths | Weaknesses |
|---|---|
| 安全品牌心智、顶级研究团队、Claude 代码/Agent 能力领先 | 算力高度依赖外部云、收入结构集中 |
| **Opportunities** | **Threats** |
| 企业级 AI 采纳加速、Agent 经济兴起 | 头部竞品资本更雄厚、开源模型追赶、版权与监管风险 |

**关键发现**：护城河正从"模型能力"向"安全合规 + 企业侧信任"迁移，这是 Anthropic 相对竞品的差异化锚点。

## 4. Insights（四段式 ×3）

**洞察 1 · 资本密度构建算力壁垒**
> 事实：Anthropic 近 12 月完成大额融资 [1][2]
> 推理：融资规模与头部竞品处于同一量级，远超第二梯队
> 结论：正在用资本密度将算力成本转为进入壁垒
> 影响：中小前沿模型玩家的窗口期持续收窄，下一步比拼将从参数转向单位算力经济性

**洞察 2 · 安全叙事是护城河而非成本**
> 事实：Anthropic 持续在 Constitutional AI、负责任扩展政策等议题上占据话语权 [1][4]
> 推理：在企业级采购链路中，"安全合规"正从加分项变为准入项
> 结论：其安全定位不是研发负担，而是 B 端订单转化器
> 影响：未来 12–18 月企业 API 市占率有望进一步集中到少数有安全背书的厂商

**洞察 3 · 版权诉讼是系统性风险而非个案**
> 事实：多家前沿模型公司面临版权诉讼，Anthropic 亦在列 [5]
> 推理：诉讼结果可能影响训练数据合规与模型经济模型
> 结论：短期不改变竞争格局，但中期可能迫使训练数据付费化
> 影响：自建高质量数据通道或独家数据协议将成为新的差异化支点

## 5. Sources

```
[1] https://www.anthropic.com/news/... — T1 官方融资与产品公告，用于估值、总部、产品字段
[2] https://www.reuters.com/technology/... — T2 路透融资报道，用于估值与领投交叉验证
[3] https://www.ft.com/content/... — T2 FT 公司画像，用于员工规模与营收线索
[4] https://www.theinformation.com/articles/... — T2 行业深度，用于竞争与商业模式
[5] https://www.courtlistener.com/... — T1 法院文书，用于版权诉讼事实
```

## 6. Notes

- **冲突仲裁**：不同来源对估值披露口径（投前/投后）存在差异，以 T1 官方公告为准，T2 作为交叉印证。
- **信息缺口**：营收与毛利未公开披露，字段留空；员工规模仅能从媒体报道估算，标注 🟡 M。
- **反向观点**：部分分析人士认为当前估值已反映未来 3 年最乐观增长，需关注企业 API 客单价与续费率以验证。
- **需二次核实**：最新一轮融资的战略投资方结构、海外数据中心布局。
- **鉴权内容**：未抓取任何需要登录的内部资料，相关字段若缺失则明确标注。

---

## 自审回看（critique 通过情况）

- [x] 所有数字字段均有脚注
- [x] 关键事实（估值、领投、诉讼）至少 2 个独立来源或 1 个 T1
- [x] 来源分级完整，T1+T2 共 5 条，达到 L2 下限
- [x] 洞察 3 条，全部四段式，其中洞察 3 为反向/风险视角
- [x] SWOT 附"关键发现"
- [x] Notes 显式声明缺口与冲突
- [x] Executive Summary ≤ 200 字，覆盖"是谁 / 状态 / 为何关注"

全部 Quality Gates 通过 ✅
