---
name: xpert-7709037523145936676
description: "商业合同与争议工作流是「法务与合规」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商业合同从起草、条款审查、风险识别、签署权限核验、修改谈判到履约争议处理的全生命周期管理。 触发：识别商业合同风险、商业合同与争议工作流、法务专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037523145936676"
  s2: "商业合同与争议工作流"
  s3: "识别商业合同风险"
  experts: ["AGT-043"]
  source: xpert-answer-pack
---
# 识别商业合同风险

> 二级工作流「商业合同与争议工作流」· 三级任务「识别商业合同风险」· tid `7709037523145936676` · 隶属专家 AGT-043 · 状态 ready

## 技能说明

商业合同与争议工作流是「法务与合规」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商业合同从起草、条款审查、风险识别、签署权限核验、修改谈判到履约争议处理的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **120单元全量核验与免检边界准确性** — 对10份合同×12条规则=120个单元逐一判定，命中46项（高18/中24/低4）、通过37项、不适用免检37项；严格执行RD-01/02仅租赁（免6）、RD-03仅涉消防（免5）、RD-04仅工程（免7）、RD-05仅涉数据采集（免6，准…
2. **商业物业租金模式与退租免租追回判定（RD-01/RD-02）** — RD-01识别CT-D02「保底加抽成叠加」6%为高风险（按CD-S01预估月销¥130万×46月算得敞口¥3,588,000.00），CT-D01取高12%通过；RD-02识别CT-D01（50%剩余+追回3月免租¥72万→¥4,140,…
3. **消防验收阻滞与装修增项环保质保判定（RD-03/RD-04）** — RD-03识别CT-D02（高¥240,000.00）与CT-D05（高¥390,000.00，未过仍结算95%）为高风险，CT-D01（¥120,000）与CT-D06（¥74,000）为中风险，CT-D07通过；RD-04识别CT-D0…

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

- 本地安装：`cp -r xpert-skills/7709037523145936676 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037523145936676/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
