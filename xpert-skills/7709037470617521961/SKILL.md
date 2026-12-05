---
name: xpert-7709037470617521961
description: "技术服务与事件响应工作流是「IT服务管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从事件发现与上报、等级判定、影响分析、应急处置到复盘改进的全链路，编排原子Skill并交付可追溯的事件管理交付物。 触发：执行技术应急预案、技术服务与事件响应工作流、IT服务台记录员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037470617521961"
  s2: "技术服务与事件响应工作流"
  s3: "执行技术应急预案"
  experts: ["AGT-047", "AGT-049"]
  source: xpert-answer-pack
---
# 执行技术应急预案

> 二级工作流「技术服务与事件响应工作流」· 三级任务「执行技术应急预案」· tid `7709037470617521961` · 隶属专家 AGT-047, AGT-049 · 状态 ready

## 技能说明

技术服务与事件响应工作流是「IT服务管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从事件发现与上报、等级判定、影响分析、应急处置到复盘改进的全链路，编排原子Skill并交付可追溯的事件管理交付物。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **事件定级与预案匹配及噪音剔除正确** — 剔除19:55演练噪音与20:10:45重复推送，锁T0=20:08、T_detect=20:10；依据峰值失败率41.6%、行锁89、6渠道及GMV ¥714,620.00判定P1且排除P0；正确匹配DR-OMS-01并排除DR-PAY-…
2. **DR-OMS-01预案12步执行与偏差核验完整** — 核验12项必选步骤：已执行12/12(100.0%)，按时通过10/12(83.3%)，精准识别S-03(L3升级滞后)与S-11(队列清零超时)2项偏差并列明大促降级开关/读写分离85%/MQ削峰关键动作
3. **11项SLA阈值逐项核验精确无误** — 11项SLA逐项列出起算/截止时刻、实测分钟数与阈值：达标9项(81.8%)，精确检出SLA-06(8.0min vs ≤5.0min，超时+3.0min)与SLA-09(92.0min vs ≤90.0min，超时+2.0min)2项未达…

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

- 本地安装：`cp -r xpert-skills/7709037470617521961 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037470617521961/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
