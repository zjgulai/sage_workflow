---
name: xpert-7709037442858651455
description: "公司战略与年度规划工作流是「公司战略与经营管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖公司级战略从环境扫描、竞争位置评估、方案测算、资源配置到审批提交的全链路决策门禁。 触发：提交公司战略审批、公司战略与年度规划工作流、审批秘书处专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037442858651455"
  s2: "公司战略与年度规划工作流"
  s3: "提交公司战略审批"
  experts: ["AGT-001", "AGT-003"]
  source: xpert-answer-pack
---
# 提交公司战略审批

> 二级工作流「公司战略与年度规划工作流」· 三级任务「提交公司战略审批」· tid `7709037442858651455` · 隶属专家 AGT-001, AGT-003 · 状态 ready

## 技能说明

公司战略与年度规划工作流是「公司战略与经营管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖公司级战略从环境扫描、竞争位置评估、方案测算、资源配置到审批提交的全链路决策门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **材料完整性核验正确** — 13项必需材料（章程必备B-01~B-06、前置程序Q-01~Q-03、附件F-01~F-04）全部报送齐备，满足受理前置
2. **G-01~G-06门禁逐项评估** — 6道门禁逐项给出通过/不通过：G-01/03/05通过、G-02/04/06不通过，每项含证据
3. **G-02前置程序版本一致性判定** — 报送V1.3与审议V1.2不一致；V1.2→V1.3发生3项实质变更（预算调整/风险新增/目标调整）未重新履行前置审议→G-02不通过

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

- 本地安装：`cp -r xpert-skills/7709037442858651455 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037442858651455/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
