---
name: xpert-7709037445798842166
description: " 触发：识别重点媒体议题、媒体关系工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037445798842166"
  s2: "媒体关系工作流"
  s3: "识别重点媒体议题"
  experts: ["AGT-029"]
  source: xpert-answer-pack
---
# 识别重点媒体议题

> 二级工作流「媒体关系工作流」· 三级任务「识别重点媒体议题」· tid `7709037445798842166` · 隶属专家 AGT-029 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件04 ISS-01~08为准：处理顺序=归一合并→有效性剔除→热度/关联评分→性质判定→综合分→分档排序→处置；基准日2025-11-18；监测窗口2025-11-04~11-18；对标范围=附件02三家竞品；22条原始记录全覆盖
2. **归一合并正确** — ISS-117（好孩子首发5条/60万）与ISS-118（贝亲跟进3条/40万）受控词集合完全一致（安全座椅立法、安全标准）→合并为1条：提及竞品并集=好孩子+贝亲、报道数=8条、总曝光=100万UV、主导竞品=好孩子62.5%、首发取11…
3. **有效性剔除正确** — 剔除4条：ISS-121（最近报道2025-10-28）与ISS-122（2025-11-01）按ISS-02a窗口外剔除；ISS-119帮宝适不在附件02对标库按ISS-02b剔除；ISS-120宠物用品受控词不在词表按ISS-02c剔除…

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

- 本地安装：`cp -r xpert-skills/7709037445798842166 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037445798842166/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
