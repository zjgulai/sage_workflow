---
name: xpert-7709037531724533558
description: " 触发：检查商品禁限售规则、商品内容与合规审核工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037531724533558"
  s2: "商品内容与合规审核工作流"
  s3: "检查商品禁限售规则"
  experts: ["AGT-044", "AGT-022"]
  source: xpert-answer-pack
---
# 检查商品禁限售规则

> 二级工作流「商品内容与合规审核工作流」· 三级任务「检查商品禁限售规则」· tid `7709037531724533558` · 隶属专家 AGT-044, AGT-022 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **批次范围与SKU索引完整性** — 正确识别2026-Q1批次共40个SKU，新准入申请24个、既有许可复审16个；逐SKU使用SKU编号、类目、目标市场、申请类型、许可号和许可状态建立索引，无遗漏、无重复、无串项。
2. **CE认证核验准确性** — 正确识别CE命中6个SKU，其中证书已过期1个、标准不匹配1个、无有效CE证书1个为硬伤，证书60日内到期2个、型号未完全覆盖1个为条件项。
3. **EPR注册核验准确性** — 正确识别EPR命中4个SKU：强制注册缺失1个、注册已过期1个、注册45日内到期1个、目标市场覆盖缺口1个；能区分包装EPR与WEEE EPR。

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

- 本地安装：`cp -r xpert-skills/7709037531724533558 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037531724533558/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
