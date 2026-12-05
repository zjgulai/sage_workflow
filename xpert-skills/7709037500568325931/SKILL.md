---
name: xpert-7709037500568325931
description: " 触发：配置站内流量资源、搜索与站内流量运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037500568325931"
  s2: "搜索与站内流量运营工作流"
  s3: "配置站内流量资源"
  experts: ["AGT-022", "AGT-032"]
  source: xpert-answer-pack
---
# 配置站内流量资源

> 二级工作流「搜索与站内流量运营工作流」· 三级任务「配置站内流量资源」· tid `7709037500568325931` · 隶属专家 AGT-022, AGT-032 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **申请台账索引与资源位核对完整性** — 正确识别52份活动申请、24个资源位坑位（首页10/搜索直达8/分类页6），逐份建立活动编码、类型、品类、目标页面、申请坑位、起止日期、预算、权重、状态与审批单号索引，无遗漏、无重复、无串项。
2. **准入规则R1-R6执行与剔除原因** — 正确识别资质通过37份、准入剔除15份；剔除原因分布：状态3、页面不匹配2、品类不匹配2、排期超窗2、权重越界2、单活动预算超限2、既有占用冲突2；每份申请最多命中一条准入原因（固定顺序取首个）。
3. **同坑位互斥仲裁与冲突识别** — 正确执行R7仲裁：识别同坑位同时段互斥冲突4起（HD-013、HD-016、HD-025、HD-026），让位方均为预算更低的资质申请；仲裁后同坑位配置活动两两不重叠、配置天数合计≤坑位可用天数。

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

- 本地安装：`cp -r xpert-skills/7709037500568325931 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037500568325931/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
