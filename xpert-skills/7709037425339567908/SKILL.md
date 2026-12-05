---
name: xpert-7709037425339567908
description: " 触发：识别数据质量异常、零售数据治理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037425339567908"
  s2: "零售数据治理工作流"
  s3: "识别数据质量异常"
  experts: ["AGT-045", "AGT-046"]
  source: xpert-answer-pack
---
# 识别数据质量异常

> 二级工作流「零售数据治理工作流」· 三级任务「识别数据质量异常」· tid `7709037425339567908` · 隶属专家 AGT-045, AGT-046 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **批次边界与输入规模复算准确** — 必须锁定2026-04订单批次与2026-05-02 09:00质检截止；输入规模准确为订单头360行、订单明细572行、支付流水326行、WMS履约事件296行、6渠道、8SKU、CNY口径
2. **四维规则引擎覆盖完整且质检记录数准确** — 必须执行DQ-C/K/T/V共16条规则（完整性4、一致性4、及时性4、有效性4），质检记录总数为4,957条；维度分母为完整性1,330、一致性1,017、及时性1,022、有效性1,588
3. **完整性异常识别准确** — 完整性命中22次：C01必填字段7/360、C02明细缺失5/342、C03支付流水缺失4/328、C04履约事件缺失6/300；须识别典型案例如XHS-20260404-200009：支付必需订单无支付成功流水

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

- 本地安装：`cp -r xpert-skills/7709037425339567908 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037425339567908/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
