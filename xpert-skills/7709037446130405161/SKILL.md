---
name: xpert-7709037446130405161
description: "关键客户销售工作流是“销售与渠道管理”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“关键客户线索或续约机会出现”启动，编排原子Skill并交付“完成方案、报价、合同和回款计划”。 触发：提交客户报价审批、关键客户销售工作流、销售经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446130405161"
  s2: "关键客户销售工作流"
  s3: "提交客户报价审批"
  experts: ["AGT-025", "AGT-036"]
  source: xpert-answer-pack
---
# 提交客户报价审批

> 二级工作流「关键客户销售工作流」· 三级任务「提交客户报价审批」· tid `7709037446130405161` · 隶属专家 AGT-025, AGT-036 · 状态 ready

## 技能说明

关键客户销售工作流是“销售与渠道管理”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“关键客户线索或续约机会出现”启动，编排原子Skill并交付“完成方案、报价、合同和回款计划”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **报价条款权限核验完整且口径正确** — 5份报价单均须完成折扣率复算与档位判定，共5项权限核验；折扣率=1-Σ报价金额/Σ标准价金额，按报价币种计算
2. **SKU行级MOQ与毛利核验完整正确** — 44行明细均须逐行判定，共44项；数量≥MOQ且行毛利率≥品类底线为达标；不通过3行：L-022/L-024 MOQ不足、L-026毛利不足
3. **双币种金额折算正确且分币种不混算** — USD/EUR分别按7.15/7.82折CNY，分币种汇总后与批次总额勾稽；USD外币7526800.00美元折53816620.00元，EUR外币3571600.00欧元折27929912.00元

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

- 本地安装：`cp -r xpert-skills/7709037446130405161 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446130405161/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
