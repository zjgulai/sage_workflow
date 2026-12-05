---
name: xpert-7709037536353931051
description: " 触发：评估需求预测误差、需求预测工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037536353931051"
  s2: "需求预测工作流"
  s3: "评估需求预测误差"
  experts: ["AGT-016"]
  source: xpert-answer-pack
---
# 评估需求预测误差

> 二级工作流「需求预测工作流」· 三级任务「评估需求预测误差」· tid `7709037536353931051` · 隶属专家 AGT-016 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评估批次与SKU主数据完整性** — 正确识别2025Q4评估批次共48个SKU×3个月=144个SKU月，逐条使用SKU编号、品类、商品名称、需求层级、基准月均销量、单价、月份、月份类型、促销活动、版本切换标记与评估口径建立索引，无遗漏、无重复、无串项。
2. **版本切换月双口径剔除执行** — 正确识别2025-11为版本切换月：当月生产预测由V2基线+V3大促系数叠加形成双口径，整体剔除出版本对比仅作观察；不得将11月误差计入V2或V3任一版本，纳入口径仅含2025-10与2025-12共96个SKU月。
3. **常规月与大促月分离评估** — 版本误差指标必须按月份类型分列：常规月(2025-10)与大促月(2025-12)分开报告，禁止合并计算版本级MAPE/Bias用于判定；V1常规月MAPE=0.030867而大促月MAPE=0.362519，合并口径会掩盖大促月失效。

## 文件地图

| 路径 | 内容 |
|---|---|
| `examples/prompt.txt` | 提示词全文 + 附件清单 |
| `references/task.md` | 任务档案（场景摘要/关键数字） |
| `references/rubric.md` | 评分标准（判分点 × 7 维） |
| `references/golden.md` | 理想执行步骤 + 黄金回复 |
| `references/meta.json` | 结构化元数据 |
| `references/doubao.md` | 豆包实测评级与输出节选 |
| `assets/inputs/` | 输入附件原文件 |
| `assets/deliverables/` | 黄金交付物样例 |

## 安装与复用

本目录是标准 Agent Skill 包（SKILL.md + references/ + assets/）。

- 本地安装：`cp -r xpert-skills/7709037536353931051 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037536353931051/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
