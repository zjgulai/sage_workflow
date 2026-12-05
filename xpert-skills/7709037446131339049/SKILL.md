---
name: xpert-7709037446131339049
description: " 触发：评估数据处理合法性、消费者与数据合规工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446131339049"
  s2: "消费者与数据合规工作流"
  s3: "评估数据处理合法性"
  experts: ["AGT-044", "AGT-043"]
  source: xpert-answer-pack
---
# 评估数据处理合法性

> 二级工作流「消费者与数据合规工作流」· 三级任务「评估数据处理合法性」· tid `7709037446131339049` · 隶属专家 AGT-044, AGT-043 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与适用范围判定正确** — 以附件03 GDPR-XB-01~08为准：对14条候选链路逐一判定适用范围——XF-07去标识化聚合报表剔除登记、XF-08 EU境内传输不适用第五章；评估对象=12条；明确中国不在充分性认定名单，须Art.46或Art.49机制
2. **角色与应有模块判定正确** — 按XB-02逐条判定GDPR角色并映射模块：M1=10条（XF-01/02/04/05/06/09/11/12/13/14，总部自主目的利用为控制者）、M2=1条（XF-03，总部受指令提供质检服务为处理者）、M4=1条（XF-10，Ady…
3. **SCC版本有效性判定正确** — 识别XF-04登记2010版SCC（2023-01签署），旧版条款自2022-12-27起全面失效→机制失效判不合法；识别2021-09-27后新签合同必须用2021/914版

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

- 本地安装：`cp -r xpert-skills/7709037446131339049 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446131339049/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
