---
name: xpert-7709037418725789481
description: " 触发：提交产品发布审批、零售产品需求与发布工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037418725789481"
  s2: "零售产品需求与发布工作流"
  s3: "提交产品发布审批"
  experts: ["AGT-009", "AGT-006"]
  source: xpert-answer-pack
---
# 提交产品发布审批

> 二级工作流「零售产品需求与发布工作流」· 三级任务「提交产品发布审批」· tid `7709037418725789481` · 隶属专家 AGT-009, AGT-006 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **发布类型与范围界定正确（REL-01/02）** — 判定App 4.2.0为大版本·全量发布（12项功能≥8且含P0核心链路变更）；发布范围=11项：F-09凭延期审批号DEF-2025-017（CHG-03）移出范围，F-12按CR-02变更后范围纳入
2. **功能验收状态裁定正确（REL-06/02）** — 以UAT验收台账为唯一权威源：10项已验收；F-07清单标注'已验收'但台账18条用例未执行、无验收记录→裁定未验收并标注数据冲突
3. **齐备率计算与P0门禁正确（REL-02）** — 齐备率=已验收10÷范围内11=90.9%≥90%；P0功能5项（F-01/F-02/F-03/F-04/F-12）全部已验收→门禁通过；F-07附处置条件（开关关闭+4.2.1补验收）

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

- 本地安装：`cp -r xpert-skills/7709037418725789481 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037418725789481/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
