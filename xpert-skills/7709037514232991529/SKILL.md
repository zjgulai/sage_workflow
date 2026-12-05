---
name: xpert-7709037514232991529
description: "商业合同与争议工作流是「法务与合规」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商业合同从起草、条款审查、风险识别、签署权限核验、修改谈判到履约争议处理的全生命周期管理。 触发：识别商业合同风险、商业合同与争议工作流、法务专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037514232991529"
  s2: "商业合同与争议工作流"
  s3: "识别商业合同风险"
  experts: ["AGT-043"]
  source: xpert-answer-pack
---
# 识别商业合同风险

> 二级工作流「商业合同与争议工作流」· 三级任务「识别商业合同风险」· tid `7709037514232991529` · 隶属专家 AGT-043 · 状态 ready

## 技能说明

商业合同与争议工作流是「法务与合规」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商业合同从起草、条款审查、风险识别、签署权限核验、修改谈判到履约争议处理的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **规则核验全覆盖与豁免边界正确** — 对10份合同逐份执行CR-01~CR-10全部10条规则（100评估单元）：精准命中70项风险（高30/中25/低15）、适用通过20项，并严格落实10项豁免边界（CB-2608买断经销豁免CR-01~03共3项，7份3PL/货代豁免CR-…
2. **货损赔付上限与盘点索赔判定（CR-01/CR-02）** — 准确识别CR-01高风险4份（CB-2602 18%、CB-2603 40%、CB-2605 22%、CB-2609 42%）、中风险3份（CB-2601 75%、CB-2606 80%、CB-2610 70%）、低1/通1/免1；准确识别…
3. **承运仓储留置权与境外管辖判定（CR-03/CR-04）** — CR-03识别4份总留置权高风险（CB-2602/CB-2603/CB-2605/CB-2609）、1份特定无宽限中风险（CB-2601）、1份限额无置换低风险（CB-2606）、3通过1豁免；CR-04识别2份排他法院+禁保全高风险（CB…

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

- 本地安装：`cp -r xpert-skills/7709037514232991529 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037514232991529/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
