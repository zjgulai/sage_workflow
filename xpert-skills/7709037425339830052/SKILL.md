---
name: xpert-7709037425339830052
description: "公司战略与年度规划工作流是「公司战略与经营管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖公司级战略从环境扫描、竞争位置评估、方案测算、资源配置到审批提交的全链路决策门禁。 触发：测算战略方案价值、公司战略与年度规划工作流、战略分析经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037425339830052"
  s2: "公司战略与年度规划工作流"
  s3: "测算战略方案价值"
  experts: ["AGT-001", "AGT-003"]
  source: xpert-answer-pack
---
# 测算战略方案价值

> 二级工作流「公司战略与年度规划工作流」· 三级任务「测算战略方案价值」· tid `7709037425339830052` · 隶属专家 AGT-001, AGT-003 · 状态 ready

## 技能说明

公司战略与年度规划工作流是「公司战略与经营管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖公司级战略从环境扫描、竞争位置评估、方案测算、资源配置到审批提交的全链路决策门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **现金流口径与NPV计算正确** — 各年经营CF=收入×毛利率−运营成本；NPV=-初始投资+ΣCF_t/1.10^t：A=3342.28、B=2335.52、C=1538.38万元
2. **情景分析与期望NPV正确** — 乐观×1.20/基准×1.00/悲观×0.75，概率25/50/25：期望NPV A=3172.72、B=2218.35、C=1422.22万元；悲观NPV三方案均转负（A=-48.98、B=-7.82、C=-784.91），C转负最深
3. **回收期与IRR计算正确** — 回收期（未折现年内插值）：A=2.83、B=2.75、C=3.12年；IRR：A=30.51%、B=33.16%、C=23.15%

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

- 本地安装：`cp -r xpert-skills/7709037425339830052 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037425339830052/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
