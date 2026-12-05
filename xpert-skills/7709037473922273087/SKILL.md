---
name: xpert-7709037473922273087
description: "供应商寻源工作流是“采购与供应链”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“品类开发或补货需求触发”启动，编排原子Skill并交付“形成可审计的候选供应商清单与推荐结论”。 触发：核验供应商经营资质、供应商寻源工作流、采购专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037473922273087"
  s2: "供应商寻源工作流"
  s3: "核验供应商经营资质"
  experts: ["AGT-014", "AGT-007"]
  source: xpert-answer-pack
---
# 核验供应商经营资质

> 二级工作流「供应商寻源工作流」· 三级任务「核验供应商经营资质」· tid `7709037473922273087` · 隶属专家 AGT-014, AGT-007 · 状态 ready

## 技能说明

供应商寻源工作流是“采购与供应链”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“品类开发或补货需求触发”启动，编排原子Skill并交付“形成可审计的候选供应商清单与推荐结论”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **核验范围与规则基线正确** — 覆盖10家候选代理商、17环授权链需求（总代直供1环/经销2环）、32个申报SKU；正确引用供货窗口2026-04-01~2026-09-30、基准日2026-03-02、补正截止2026-03-23与三级分级规则（任一V→否决、任一C→限…
2. **断链判定与归因正确** — 识别两类断链：AGT-09缺品牌方→芙蕾贸易L1授权书且品牌方总代名单确认不在册→V-CHAIN-MISS；AGT-05津羽商事L1于2025-12-31到期、基准日已失效61天→V-CHAIN-EXP；两家均判否决并归因到具体失效环
3. **转授权条款核验正确** — 7家经销全部核验上级授权书转授权条款：5家载明允许转授权（含备案条件），AGT-04上级羽联贸易L1载明「不得转授予任何第三方」→其L2经销授权无效→V-SUBAUTH否决，AGT-09上级L1缺环无从核验转授权（按断链否决）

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

- 本地安装：`cp -r xpert-skills/7709037473922273087 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037473922273087/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
