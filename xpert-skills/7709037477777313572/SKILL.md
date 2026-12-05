---
name: xpert-7709037477777313572
description: "商业合同与争议工作流是「法务与合规」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商业合同从起草、条款审查、风险识别、签署权限核验、修改谈判到履约争议处理的全生命周期管理。 触发：生成合同修改建议、商业合同与争议工作流、法务专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037477777313572"
  s2: "商业合同与争议工作流"
  s3: "生成合同修改建议"
  experts: ["AGT-043"]
  source: xpert-answer-pack
---
# 生成合同修改建议

> 二级工作流「商业合同与争议工作流」· 三级任务「生成合同修改建议」· tid `7709037477777313572` · 隶属专家 AGT-043 · 状态 ready

## 技能说明

商业合同与争议工作流是「法务与合规」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商业合同从起草、条款审查、风险识别、签署权限核验、修改谈判到履约争议处理的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **逐条审查覆盖率与多币种配额核算准确性** — 16条条款（CL-01~CL-16）全覆盖审查，且按R-01（USD/CNY=7.10、EUR/CNY=7.80）准确折算四区域配额：LA-P01 $620,000（¥4,402,000）、NY-P01 $560,000（¥3,976,00…
2. **R-02修改建议类型四分法判定准确性** — 严格按R-02判定16条建议类型分布（分母=16条）：坚持我方6条（6/16=37.5%，CL-01~06）、折中修订6条（6/16=37.5%，CL-07~12）、接受对方修订2条（2/16=12.5%，CL-13、CL-14）、新增条款…
3. **R-03红线条款识别与审批权限匹配准确性** — 精准识别全部8条红线条款（8/16=50.0%）：一级红线5条（CL-01/02/03/04/05）对应「法务总监+CFO会签」；二级红线3条（CL-06/07/15）对应「法务总监审批」；其余8条非红线由「法务经理+商务联合决策」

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

- 本地安装：`cp -r xpert-skills/7709037477777313572 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037477777313572/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
