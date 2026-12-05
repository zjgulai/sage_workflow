---
name: xpert-7709037538661224235
description: " 触发：核验客户主体信息、关键客户销售工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037538661224235"
  s2: "关键客户销售工作流"
  s3: "核验客户主体信息"
  experts: ["AGT-025", "AGT-036"]
  source: xpert-answer-pack
---
# 核验客户主体信息

> 二级工作流「关键客户销售工作流」· 三级任务「核验客户主体信息」· tid `7709037538661224235` · 隶属专家 AGT-025, AGT-036 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **复核范围与存量客户索引完整性** — 正确识别2026年度主体复核批次共25家存量客户，逐户使用客户编号、名称、渠道类型、所在区域、责任客户经理、年采购额、信用额度、合同供货类目、合同编号、合同到期日、合作起始日和证据位置建立索引，无遗漏、无重复、无串项。
2. **主体身份核验与USCC变更阻断识别** — 正确识别主体身份偏差3家，其中轻微1、重大1、阻断1；USCC与名称、主体状态与基线一致为一致，名称非实质变更为轻微、实质变更为重大、USCC变更或主体注销吊销为阻断。
3. **登记事项变更检测与恰压线分级** — 正确识别登记事项偏差5家，其中轻微2、重大1、阻断2；法人变更/跨区迁移/资本20%-50%/范围删除非供货类目为重大，名录/资本>50%/范围删除供货类目为阻断，资本恰好20%轻微、恰好50%重大恰压线。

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

- 本地安装：`cp -r xpert-skills/7709037538661224235 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037538661224235/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
