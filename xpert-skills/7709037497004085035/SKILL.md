---
name: xpert-7709037497004085035
description: "核验贸易限制清单是「关务与贸易合规工作流」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖禁运辖区判定、受限名单（SDN/实体清单/UN/WRO）精确与模糊匹配、两用物项管制属性评估、危险品与行业准入法规核验及五级结论输出的全流程合规管理。 触发：核验贸易限制清单、关务与贸易合规工作流、合规经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037497004085035"
  s2: "关务与贸易合规工作流"
  s3: "核验贸易限制清单"
  experts: ["AGT-019", "AGT-044"]
  source: xpert-answer-pack
---
# 核验贸易限制清单

> 二级工作流「关务与贸易合规工作流」· 三级任务「核验贸易限制清单」· tid `7709037497004085035` · 隶属专家 AGT-019, AGT-044 · 状态 ready

## 技能说明

核验贸易限制清单是「关务与贸易合规工作流」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖禁运辖区判定、受限名单（SDN/实体清单/UN/WRO）精确与模糊匹配、两用物项管制属性评估、危险品与行业准入法规核验及五级结论输出的全流程合规管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **核验对象全覆盖** — 对附件02全部21个对象（市场7+SKU10+伙伴4）逐一判定，无遗漏、无编造对象
2. **市场准入判定正确** — 7个市场判定：GCC六国=准入、伊拉克=暂缓准入（部分制裁辖区专项评估）
3. **认证清单前置条件识别** — 正确判定带电SKU认证要求：P-05/P-07 G-Mark+TDRA/CST无线型式核准、P-06 ECAS、P-09 GSO食品接触、P-03化妆品通报；非电SKU无强制认证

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

- 本地安装：`cp -r xpert-skills/7709037497004085035 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037497004085035/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
