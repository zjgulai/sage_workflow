---
name: xpert-7709037467140067126
description: " 触发：识别客户投诉责任、客户投诉处理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467140067126"
  s2: "客户投诉处理工作流"
  s3: "识别客户投诉责任"
  experts: ["AGT-037"]
  source: xpert-answer-pack
---
# 识别客户投诉责任

> 二级工作流「客户投诉处理工作流」· 三级任务「识别客户投诉责任」· tid `7709037467140067126` · 隶属专家 AGT-037 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **判定范围与工单粒度完整** — 覆盖16件工单CP-01~16并逐件给出归因结论；明确五方主体枚举（供应商质量/物流履约/客服服务/产品本身/平台规则）与判定基准日2025-12-22；不遗漏不合并
2. **客户诉求与事实提取正确** — 16件均提取客户主张、核实事实、客户证据与证据缺口；事实陈述与附件02一致不篡改；CP-09证据缺口单独标记
3. **证据链归集与指向标注正确** — 60条证据全部入链；每条标注来源附件/凭证号/指向主体或排除方/规则依据；排除性证据单独标注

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

- 本地安装：`cp -r xpert-skills/7709037467140067126 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467140067126/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
