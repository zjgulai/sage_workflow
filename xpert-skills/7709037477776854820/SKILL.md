---
name: xpert-7709037477776854820
description: "技术服务与事件响应工作流是「IT服务管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从事件发现与上报、等级判定、影响分析、应急处置到复盘改进的全链路，编排原子Skill并交付可追溯的事件管理交付物。 触发：执行技术应急预案、技术服务与事件响应工作流、IT服务台记录员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037477776854820"
  s2: "技术服务与事件响应工作流"
  s3: "执行技术应急预案"
  experts: ["AGT-047", "AGT-049"]
  source: xpert-answer-pack
---
# 执行技术应急预案

> 二级工作流「技术服务与事件响应工作流」· 三级任务「执行技术应急预案」· tid `7709037477776854820` · 隶属专家 AGT-047, AGT-049 · 状态 ready

## 技能说明

技术服务与事件响应工作流是「IT服务管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从事件发现与上报、等级判定、影响分析、应急处置到复盘改进的全链路，编排原子Skill并交付可追溯的事件管理交付物。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **P1定级纠偏与SEC-EDGE-02预案匹配正确** — 明确识别18:10初始告警被L1误标为P2、18:22纠偏为P1；引用5xx峰值38.6%(>=10%)、CC占比74.5%(>=60%)、Redis连接池100%与EU日志风险作为P1依据；唯一匹配SEC-EDGE-02(v2.4)并排除…
2. **PST/UTC/CET多时区对齐与12项SLA逐项核验准确** — 准确执行UTC=PST+8h、CET=PST+9h转换（事件窗18:10~21:05 PST / 11-28 02:10~05:05 UTC / 03:10~06:05 CET）；完成SLA-01~SLA-12逐项重算，得出8/12达标(6…
3. **跨线升级路径触发判定与边界校验完整** — 正确核验6条升级路径：ESC-01/02/03/04/05共5条应触发且全部实际触发（其中ESC-05 PR到位37m>30m响应逾期，ESC-04 GDPR法务12m通报+14m清缓存免72h外部通报）；ESC-06因峰值带宽14.2Gb…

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

- 本地安装：`cp -r xpert-skills/7709037477776854820 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037477776854820/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
