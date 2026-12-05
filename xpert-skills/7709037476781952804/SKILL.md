---
name: xpert-7709037476781952804
description: "商品质量标准工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品质量标准从指标定义、风险识别、标准编制、发布审批到复审触发的全生命周期管理。 触发：发布商品质量标准、商品质量标准工作流、质量标准专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037476781952804"
  s2: "商品质量标准工作流"
  s3: "发布商品质量标准"
  experts: ["AGT-018"]
  source: xpert-answer-pack
---
# 发布商品质量标准

> 二级工作流「商品质量标准工作流」· 三级任务「发布商品质量标准」· tid `7709037476781952804` · 隶属专家 AGT-018 · 状态 ready

## 技能说明

商品质量标准工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品质量标准从指标定义、风险识别、标准编制、发布审批到复审触发的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **三级标准衔接判定完整** — 对国标/行标/企标逐条给出衔接关系，18条衔接判定齐全，类型分布为企标加严4/不低于国标7/企标补充4/法规衔接新增2/直接引用+边界补充1，全部判定符合、无低于国标条款
2. **企标加严与补充区分正确** — 正确区分企标加严（pH 4.5~7.5、回渗量≤1.5g、渗透量分尺码、异味判据细化）与企标补充（表面干爽≤30s、批次一致性、色牢度族扩充、检验分级判定）与法规衔接新增（荧光增白剂/重金属）
3. **V2.0→V3.0条款级变更diff完整** — 15条V3.0条款逐条给出V2.0对照，变更分布=修订12/沿用2（外观、运输贮存）/新增1（废止条款登记），无遗漏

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

- 本地安装：`cp -r xpert-skills/7709037476781952804 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037476781952804/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
