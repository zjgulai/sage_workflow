---
name: xpert-7709037446130519849
description: "客户生命周期运营工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖客户分层、阶段判定、转化监控、预警触达与复购增长的全周期运营管理。 触发：监控客户阶段转化、客户生命周期运营工作流、客户生命周期运营经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446130519849"
  s2: "客户生命周期运营工作流"
  s3: "监控客户阶段转化"
  experts: ["AGT-034"]
  source: xpert-answer-pack
---
# 监控客户阶段转化

> 二级工作流「客户生命周期运营工作流」· 三级任务「监控客户阶段转化」· tid `7709037446130519849` · 隶属专家 AGT-034 · 状态 ready

## 技能说明

客户生命周期运营工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖客户分层、阶段判定、转化监控、预警触达与复购增长的全周期运营管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **四周AIPL判定完整执行** — 对附件02全部197条事件按客户聚合后，对60名客户在W1~W4四个快照逐一判定阶段，周度分布=W1认知21/兴趣22/购买15/忠诚2、W2=11/21/20/8、W3=10/17/20/13、W4=10/15/22/13
2. **判定优先级与跃迁边界处理正确** — 正确应用L>P>I>A取最高阶段与只升不降：CU-108无兴趣行为直接购买并复购→W1=A、W2起=L；CU-119兴趣11-09与首单11-11同周→W1=P；CU-113路径A→I→L；13名忠诚客户均为订单≥2
3. **基线快照与环比口径一致** — W1分布与附件04基线一致（21/22/15/2），并正确计算相邻周环比：W2=-10/-1/+5/+6、W3=-1/-4/0/+5、W4=0/-2/+2/0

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

- 本地安装：`cp -r xpert-skills/7709037446130519849 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446130519849/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
