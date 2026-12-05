---
name: xpert-7709037497003282219
description: "商业内容审编发布工作流是“品牌营销与内容运营”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“内容需求或发布计划到达”启动，编排原子Skill并交付“完成商业内容审编、规则检查与发布执行”。 触发：发布商业内容、商业内容审编发布工作流、品牌内容经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037497003282219"
  s2: "商业内容审编发布工作流"
  s3: "发布商业内容"
  experts: ["AGT-030", "AGT-031"]
  source: xpert-answer-pack
---
# 发布商业内容

> 二级工作流「商业内容审编发布工作流」· 三级任务「发布商业内容」· tid `7709037497003282219` · 隶属专家 AGT-030, AGT-031 · 状态 ready

## 技能说明

商业内容审编发布工作流是“品牌营销与内容运营”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“内容需求或发布计划到达”启动，编排原子Skill并交付“完成商业内容审编、规则检查与发布执行”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **48条计划全覆盖与四档计数正确** — 对附件02全部48条发布计划逐条核验并输出P0/P1/P2/通过四档，判定计数=P0 6/P1 10/P2 4/通过28
2. **三阶段发布窗口判定正确（PC-001~003）** — 5条窗口外计划全部识别且规则引用正确：P-01预告96h>72h、P-10预告17h<24h（PC-001）；P-14切片16h>14h（PC-002）；P-32战报58h>48h、P-40战报10h<12h（PC-003），均判P1
3. **授权有效性分级正确（PC-006/008②）** — 4条授权违规定级正确：P-05（AUTH-M2失效2025-12-31）与P-20（达人授权AUTH-KOL-3止01-20）判P0已过期；P-37（AUTH-CH仅微博/小红书不含抖音自播）判P0渠道不匹配；P-11（AUTH-KOL-2…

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

- 本地安装：`cp -r xpert-skills/7709037497003282219 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037497003282219/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
