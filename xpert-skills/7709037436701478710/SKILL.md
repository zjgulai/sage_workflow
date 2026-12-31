---
name: xpert-7709037436701478710
description: " 触发：定义达人筛选标准、达人筛选与合作工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037436701478710"
  s2: "达人筛选与合作工作流"
  s3: "定义达人筛选标准"
  experts: ["AGT-033"]
  source: xpert-answer-pack
---
# 定义达人筛选标准

> 二级工作流「达人筛选与合作工作流」· 三级任务「定义达人筛选标准」· tid `7709037436701478710` · 隶属专家 AGT-033 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与状态体系定义正确** — 明确互动率/转化率/退货率/垂直度定义与统计窗口；单合作ROI=GMV×(1-退货率)×40.400000%混合毛利/合作成本；混合毛利由附件04销售结构0.55×44%+0.45×36%推导；基准日2025-11-10；状态体系四值（准入…
2. **合规红线闸应用正确** — INF-W08虚假宣传处罚距基准7.0个月（24个月内）绝对排除；INF-H06刷量7.7个月（12个月内）排除；INF-H03软广5.1个月（12个月内）限制性处置（降层/试合作/内容预审/禁独家类措施）；INF-N05软广13.8个月（…
3. **分层粉丝边界推导正确** — 头部≥500k、腰部50k-500k、尾部-素人1k-50k；推导引用基准分布（500k+池960占9.600000%、1M+仅240占2.400000%）与超头部成本证据（INF-H01成本$34,000且ROI 1.112616失败、案…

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

- 本地安装：`cp -r xpert-skills/7709037436701478710 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037436701478710/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
