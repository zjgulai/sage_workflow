---
name: xpert-7709037448730513195
description: " 触发：汇总业务预算假设、年度预算与滚动预测工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037448730513195"
  s2: "年度预算与滚动预测工作流"
  s3: "汇总业务预算假设"
  experts: ["AGT-041"]
  source: xpert-answer-pack
---
# 汇总业务预算假设

> 二级工作流「年度预算与滚动预测工作流」· 三级任务「汇总业务预算假设」· tid `7709037448730513195` · 隶属专家 AGT-041 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **滚动修订范围与版本对照口径** — 正确识别本次任务为双12后2027Q1滚动预测假设增量修订：以年度基线版本BL-2027-01为对照基准、输出修订版本FC-2027Q1-R1，仅覆盖2027-01~2027-03窗口；纳入条件=已通过∩R1∩Q1∩修订值≠原值四重判定；与…
2. **修订申请台账完整性与字段核验** — 附件03全部56条修订申请逐条建立索引，字段含修订单号、假设编号、假设域、适用渠道/品类、影响月份、原假设值、双12实际值、双12参照值、实际偏差、偏差率、偏差原因、修订值、证据来源、审批状态、生效版本、回溯标记、申请部门、申请日期；无遗漏…
3. **双12偏差复核与显著性判定** — 双12实际值按假设域观测指标口径对附件02台账聚合（12范围×13假设域），双12参照值取自附件01预算参照表；实际偏差=实际-参照、偏差率=偏差÷参照；|偏差率|≥10%判显著，恰=10%判显著；新增假设偏差字段以—表示。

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

- 本地安装：`cp -r xpert-skills/7709037448730513195 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037448730513195/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
