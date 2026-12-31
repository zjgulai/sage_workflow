---
name: xpert-7709037531724222262
description: "搜索与站内流量运营工作流是「站内流量与广告增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品关键词从候选池采集、相关性判定、效率过滤到投放分层与否定词管理的全链路质量门禁。 触发：筛选商品目标关键词、搜索与站内流量运营工作流、广告投放专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037531724222262"
  s2: "搜索与站内流量运营工作流"
  s3: "筛选商品目标关键词"
  experts: ["AGT-022", "AGT-032"]
  source: xpert-answer-pack
---
# 筛选商品目标关键词

> 二级工作流「搜索与站内流量运营工作流」· 三级任务「筛选商品目标关键词」· tid `7709037531724222262` · 隶属专家 AGT-022, AGT-032 · 状态 ready

## 技能说明

搜索与站内流量运营工作流是「站内流量与广告增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品关键词从候选池采集、相关性判定、效率过滤到投放分层与否定词管理的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与状态词汇执行正确** — 明确240条候选词、8个SKU、数据窗口2025-11-01~2025-11-10、决策基准日2025-11-15、投放窗口4天、总上限40条/单SKU6条、9种互斥状态、百分比6dp、金额ROUND_HALF_UP、流量/财务预测按行2位…
2. **冷启动转化率替代正确** — SKU-FS-001/002=3.570000%、SKU-FS-006=4.320000%、SKU-FS-008=3.825000%使用三级类目；SKU-FS-003/004/005=3.000000%、SKU-FS-007=2.70000…
3. **SKU×关键词相关性评分正确** — 按证据组件计算1920个组合；目标词相关性范围60~92，57个关键词存在至少2个合格SKU候选对；不得只按关键词字面主观分配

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

- 本地安装：`cp -r xpert-skills/7709037531724222262 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037531724222262/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
