---
name: xpert-7709037523146460964
description: "门店日常经营工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店商品可售率监控、销售目标达成、运营任务调整、经营异常识别与整改的全周期经营管理。 触发：调整门店运营任务、门店日常经营工作流、门店运营经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037523146460964"
  s2: "门店日常经营工作流"
  s3: "调整门店运营任务"
  experts: ["AGT-025", "AGT-021"]
  source: xpert-answer-pack
---
# 调整门店运营任务

> 二级工作流「门店日常经营工作流」· 三级任务「调整门店运营任务」· tid `7709037523146460964` · 隶属专家 AGT-025, AGT-021 · 状态 ready

## 技能说明

门店日常经营工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店商品可售率监控、销售目标达成、运营任务调整、经营异常识别与整改的全周期经营管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **任务执行率分级判定完整且口径正确** — 12家均须完成执行率复算与四级分级，共120个任务实例；按时完成395、逾期7、未完成78，整体执行率82.291667%；分级为优秀3/良好3/预警4/落后2
2. **TASK规则驱动调整动作正确** — 按TASK-A1~A4输出逐店调整动作：优秀维持全频次、良好P3×0.5、预警P3暂停+P2×0.5、落后例行全暂停；不得跳过规则或自创动作
3. **大促任务包启用判定正确** — 优秀/良好/预警10家启用标准大促包（56.00h），落后2家仅启用精简大促包核心3项（30.00h）；启用条件与分级绑定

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

- 本地安装：`cp -r xpert-skills/7709037523146460964 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037523146460964/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
