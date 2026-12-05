---
name: xpert-7709037446130356009
description: " 触发：汇总业务预算假设、年度预算与滚动预测工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446130356009"
  s2: "年度预算与滚动预测工作流"
  s3: "汇总业务预算假设"
  experts: ["AGT-041"]
  source: xpert-answer-pack
---
# 汇总业务预算假设

> 二级工作流「年度预算与滚动预测工作流」· 三级任务「汇总业务预算假设」· tid `7709037446130356009` · 隶属专家 AGT-041 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **预算假设汇总范围与原始台账完整性** — 正确识别本次汇总为2027年度预算基线首轮全量假设，覆盖天猫/京东/抖音/小程序/小红书5渠道×奶粉/纸尿裤/湿巾/洗护/辅食/喂养器具6品类=30个假设单元格，6个责任部门提交的全部原始记录逐条建立索引（假设编号/部门/渠道/品类/粒度/…
2. **统一口径归一执行** — 对全部原始提交执行口径归一：币种≠CNY剔除、金额单位=万元×10000归一、税率口径=含税÷1.13归一为不含税、比率统一小数比率、金额统一元，归一与剔除逐条登记差异说明。
3. **时间粒度判定与降级采纳** — 单元格存在年度粒度记录时非年度记录剔除；无年度记录进入降级池按版本→置信→部门权威序取最优一条降级采纳并标记粒度降级，其余非最优记录剔除。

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

- 本地安装：`cp -r xpert-skills/7709037446130356009 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446130356009/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
