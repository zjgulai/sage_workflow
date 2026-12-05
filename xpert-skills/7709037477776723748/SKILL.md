---
name: xpert-7709037477776723748
description: "技术服务与事件响应工作流是「IT服务管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从事件发现与上报、等级判定、影响分析、应急处置到复盘改进的全链路，编排原子Skill并交付可追溯的事件管理交付物。 触发：识别技术事件等级、技术服务与事件响应工作流、IT服务台专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037477776723748"
  s2: "技术服务与事件响应工作流"
  s3: "识别技术事件等级"
  experts: ["AGT-047", "AGT-049"]
  source: xpert-answer-pack
---
# 识别技术事件等级

> 二级工作流「技术服务与事件响应工作流」· 三级任务「识别技术事件等级」· tid `7709037477776723748` · 隶属专家 AGT-047, AGT-049 · 状态 ready

## 技能说明

技术服务与事件响应工作流是「IT服务管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从事件发现与上报、等级判定、影响分析、应急处置到复盘改进的全链路，编排原子Skill并交付可追溯的事件管理交付物。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **R-01上报单受理与无效单剔除正确** — 14起上报单全量核验：剔除重复上报2起（INC-BF-004并入INC-BF-003、INC-BF-011并入INC-BF-008）及误报无效2起（INC-BF-006压测演练、INC-BF-013探针抖动），有效事件10起；规避虚增损失$…
2. **多币种USD交叉折算与经济损失核算正确** — 按USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41折算USD（四舍五入至美分）：10起有效事件GMV损失$34,894.88+直接资损$10,733.39=总经济损失$45,628.27 USD（折CNY ¥32…
3. **R-02业务影响档与同窗基线损失占比判定正确** — 全部指标严格采用附件04 SRE核验实测值，按「同窗基线GMV=Σ小时基线×时长/60」计算占比，取四项指标最高命中档：I4=1（INC-BF-001）、I3=3（INC-BF-005占比75.0%/INC-BF-008/INC-BF-00…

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

- 本地安装：`cp -r xpert-skills/7709037477776723748 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037477776723748/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
