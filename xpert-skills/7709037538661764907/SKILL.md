---
name: xpert-7709037538661764907
description: "商品与内容治理工作流是「平台治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖违规线索受理、规则匹配、证据核验、处置审批与整改跟踪的全链路质量门禁。 触发：匹配平台处置规则、商品与内容治理工作流、内容治理运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037538661764907"
  s2: "商品与内容治理工作流"
  s3: "匹配平台处置规则"
  experts: ["AGT-045", "AGT-022"]
  source: xpert-answer-pack
---
# 匹配平台处置规则

> 二级工作流「商品与内容治理工作流」· 三级任务「匹配平台处置规则」· tid `7709037538661764907` · 隶属专家 AGT-045, AGT-022 · 状态 ready

## 技能说明

商品与内容治理工作流是「平台治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖违规线索受理、规则匹配、证据核验、处置审批与整改跟踪的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **版本条款对照完整正确** — 19项条款级变更全覆盖：定义收紧1（GV-01信号词6→11项）、梯度调整12、新增条款3（GV-01补证/GV-03同一权利人升级/GV-04标价对比独立计次）、删除条款1（GV-02首次补证免处罚）、口径调整2（GV-05渠道归并/GV…
2. **GV-V1.2口径重判正确** — 21条案件按GV-V1.2条款重判：V-01信号词6项命中判定、V-02情形a/b与首次补证条款、V-03近12月累计、V-04累计档位、V-05入口计数、V-06原始投诉条数
3. **GV-V2.0口径重判正确** — 21条案件按GV-V2.0条款重判：信号词11项、各档新扣分值、GV-02补证条款废止、GV-03同一权利人不限窗口、GV-04标价对比独立计次、GV-05渠道归并、GV-06有效投诉次数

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

- 本地安装：`cp -r xpert-skills/7709037538661764907 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037538661764907/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
