---
name: xpert-7709037456607399743
description: "公司战略与年度规划工作流是「公司战略」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖行业趋势研判、竞争位置评估、战略选项制定、方案价值测算、资源预算配置与战略审批提交的年度规划全链路决策门禁。 触发：配置战略资源预算、公司战略与年度规划工作流、战略规划专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037456607399743"
  s2: "公司战略与年度规划工作流"
  s3: "配置战略资源预算"
  experts: ["AGT-001", "AGT-003"]
  source: xpert-answer-pack
---
# 配置战略资源预算

> 二级工作流「公司战略与年度规划工作流」· 三级任务「配置战略资源预算」· tid `7709037456607399743` · 隶属专家 AGT-001, AGT-003 · 状态 ready

## 技能说明

公司战略与年度规划工作流是「公司战略」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖行业趋势研判、竞争位置评估、战略选项制定、方案价值测算、资源预算配置与战略审批提交的年度规划全链路决策门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **预算框架计算正确** — 按TB-01/02/03算出：三年总额US$12,600,000（各年US$4,200,000）、机动金底线US$420,000/年（10%）、可分配额度US$3,780,000/年
2. **P0举措分年度全额保障** — J1东南亚（2026:1,800,000/2027:900,000/2028:500,000）+J2中台（600,000/400,000/300,000）各年需求全额保障，三年合计US$4,500,000
3. **P1分年度分配规则正确执行** — 按ROI=三年累计增量净利÷三年总需求降序J3(2.77)>J4(2.40)>J5(2.10)>J6(1.95)：2026年仅J3 US$900,000全额（余480,000不足J4 800,000/J5 700,000/J6 600,00…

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

- 本地安装：`cp -r xpert-skills/7709037456607399743 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037456607399743/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
