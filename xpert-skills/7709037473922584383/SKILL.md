---
name: xpert-7709037473922584383
description: "商业内容审编发布工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商业内容脚本编辑、平台规则检查、广告标识核验、审编发布与复盘的全链路质量门禁。 触发：发布商业内容、商业内容审编发布工作流、内容审核专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037473922584383"
  s2: "商业内容审编发布工作流"
  s3: "发布商业内容"
  experts: ["AGT-030", "AGT-031"]
  source: xpert-answer-pack
---
# 发布商业内容

> 二级工作流「商业内容审编发布工作流」· 三级任务「发布商业内容」· tid `7709037473922584383` · 隶属专家 AGT-030, AGT-031 · 状态 ready

## 技能说明

商业内容审编发布工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商业内容脚本编辑、平台规则检查、广告标识核验、审编发布与复盘的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **核查范围与处置顺序完整** — 对附件01全部20条任务执行SCH-01~10核验；按取消→转人工→补件后发布→延期→按期发布顺序判定，命中即定
2. **取消类判定准确** — 识别T-01（KOL-RED-02授权2025-11-30到期且已解约）与T-02（KS内容审核=驳回）2条取消
3. **转人工类判定准确** — 识别T-03（资源位固定12-10且当日抖音已锁定3条达日上限）与T-04（报备号PD-88421登记达人KOL-RED-07与任务达人KOL-RED-05不符）2条转人工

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

- 本地安装：`cp -r xpert-skills/7709037473922584383 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037473922584383/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
