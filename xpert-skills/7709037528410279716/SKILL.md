---
name: xpert-7709037528410279716
description: "门店促销执行工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店促销方案解析、规则配置、执行监控、折扣合规核查与促销复盘的全链路管理。 触发：解析门店促销规则、门店促销执行工作流、促销执行专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037528410279716"
  s2: "门店促销执行工作流"
  s3: "解析门店促销规则"
  experts: ["AGT-026", "AGT-025"]
  source: xpert-answer-pack
---
# 解析门店促销规则

> 二级工作流「门店促销执行工作流」· 三级任务「解析门店促销规则」· tid `7709037528410279716` · 隶属专家 AGT-026, AGT-025 · 状态 ready

## 技能说明

门店促销执行工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店促销方案解析、规则配置、执行监控、折扣合规核查与促销复盘的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **条款全覆盖解析完整（G-01~15→原子规则）** — G-01~15全部条款被解析为原子规则，满赠每一档（含档3国内/北美赠品映射差异）、每条买赠拆独立规则，通用条款各为一条
2. **满赠阶梯条件映射正确** — 档1满399元(CNY)/55刀(USD)赠FW-80×1、档2满899元/125刀赠MP-60×1、档3满1599元/225刀赠SW-01×1（国内店）或BS-4P×1（北美店）；取最高达成档每单限赠1次不重复赠低档
3. **买赠条件映射正确** — 买BB-1000赠BB-Rain（国内店）/赠SC-250（北美店等价）、买CM-90赠MP-60、买NB-Pull×2赠FW-80、NB-DB01买三赠一（限20件/店/日）、TK-100买一赠一（限8组/店/日），主品-赠品-数量-限量…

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

- 本地安装：`cp -r xpert-skills/7709037528410279716 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037528410279716/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
