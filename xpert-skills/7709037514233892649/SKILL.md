---
name: xpert-7709037514233892649
description: "商品与内容治理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖平台商品与内容违规从线索核验、证据确认、处置决策到审批提交与留痕的全链路质量门禁。 触发：跟踪违规整改状态、商品与内容治理工作流、治理运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037514233892649"
  s2: "商品与内容治理工作流"
  s3: "跟踪违规整改状态"
  experts: ["AGT-045", "AGT-022"]
  source: xpert-answer-pack
---
# 跟踪违规整改状态

> 二级工作流「商品与内容治理工作流」· 三级任务「跟踪违规整改状态」· tid `7709037514233892649` · 隶属专家 AGT-045, AGT-022 · 状态 ready

## 技能说明

商品与内容治理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖平台商品与内容违规从线索核验、证据确认、处置决策到审批提交与留痕的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **状态分布准确** — 42件分布：已通过8/待复检15/逾期提交待复检4/整改中9/逾期未提交5/驳回1，百分比标注分母=42；未结34件
2. **优先级评分公式正确** — 综合分=S1影响面×2+S2紧迫×2+S3复杂度；S1按大促链接数0=1/1-4=2/5-9=3/10-19=4/≥20=5；S2按剩余天数≤1=5/=2=4/=3=3/=4=2/≥5=1且已逾期=5；S3低1/中2/高3
3. **P0/P1/P2分档与排序正确** — 未结34件分档P0=18/P1=13/P2=3；排序按综合分降序、同分期限升序、再通知号；头部P0含ZG-0001/0005/0020/0022（23分）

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

- 本地安装：`cp -r xpert-skills/7709037514233892649 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037514233892649/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
