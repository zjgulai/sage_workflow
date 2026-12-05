---
name: xpert-7709037511327256374
description: "客户生命周期运营工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖客户分层、阶段判定、转化监控、预警触达与复购增长的全周期运营管理。 触发：监控客户阶段转化、客户生命周期运营工作流、客户生命周期运营经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037511327256374"
  s2: "客户生命周期运营工作流"
  s3: "监控客户阶段转化"
  experts: ["AGT-034"]
  source: xpert-answer-pack
---
# 监控客户阶段转化

> 二级工作流「客户生命周期运营工作流」· 三级任务「监控客户阶段转化」· tid `7709037511327256374` · 隶属专家 AGT-034 · 状态 ready

## 技能说明

客户生命周期运营工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖客户分层、阶段判定、转化监控、预警触达与复购增长的全周期运营管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **沉睡池判定完整执行** — 对附件02全部269笔订单按客户ID聚合后，以2025-10-01为基准按WK-001判定沉睡池：最近下单≤2025-07-02且有订单的90名客户入池，110名客户中剔除20名非沉睡客户
2. **池口径与边界值处理正确** — 正确处理三类边界：CU-004最近下单2025-07-02（距基准91天）入池；CU-091最近下单2025-07-03（恰90天）不入池；CU-109/CU-110无订单不入池；明确10月后新订单不改变池资格
3. **触达判定口径正确** — 按WK-002以附件03送达状态'成功'为准：82名沉睡客户至少1次送达成功计已触达；8名客户全渠道失败为未触达（邮件退信3/短信停机3/企微删好友1/push未送达1）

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

- 本地安装：`cp -r xpert-skills/7709037511327256374 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037511327256374/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
