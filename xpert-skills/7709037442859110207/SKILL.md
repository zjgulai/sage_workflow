---
name: xpert-7709037442859110207
description: "供应商寻源工作流是“采购与供应链”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“品类开发或补货需求触发”启动，编排原子Skill并交付“形成可审计的候选供应商清单与推荐结论”。 触发：核验供应商经营资质、供应商寻源工作流、采购专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037442859110207"
  s2: "供应商寻源工作流"
  s3: "核验供应商经营资质"
  experts: ["AGT-014", "AGT-007"]
  source: xpert-answer-pack
---
# 核验供应商经营资质

> 二级工作流「供应商寻源工作流」· 三级任务「核验供应商经营资质」· tid `7709037442859110207` · 隶属专家 AGT-014, AGT-007 · 状态 ready

## 技能说明

供应商寻源工作流是“采购与供应链”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“品类开发或补货需求触发”启动，编排原子Skill并交付“形成可审计的候选供应商清单与推荐结论”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **核验范围与分级规则正确** — 覆盖11家工厂、33张证照（营业执照/SC证/排污证各11张）；正确说明V1~V5一票否决、补正触发与三级分级规则；基准日2025-12-15、补正截止2026-01-05
2. **营业执照真实性与主体门槛判定正确** — 官方查验存续11/11；FAC-10成立日期2024-06-20、至基准日约1.5年<3年→V5否决；注册资本门槛≥1,000万元全部达标
3. **经营范围关键词命中判定正确** — 10/11家经营范围覆盖全部申报品类；FAC-02/FAC-11以“特殊膳食食品生产”组内备选项语义命中谷类辅食与婴幼儿饼干判定覆盖；FAC-05申报果泥但缺罐装辅食关键词组→V3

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

- 本地安装：`cp -r xpert-skills/7709037442859110207 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037442859110207/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
