---
name: xpert-7709037467140165430
description: "公司战略与年度规划工作流是「公司战略与经营管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖公司级战略从环境扫描、竞争位置评估、方案测算、资源配置到审批提交的全链路决策门禁。 触发：提交公司战略审批、公司战略与年度规划工作流、审批秘书处专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467140165430"
  s2: "公司战略与年度规划工作流"
  s3: "提交公司战略审批"
  experts: ["AGT-001", "AGT-003"]
  source: xpert-answer-pack
---
# 提交公司战略审批

> 二级工作流「公司战略与年度规划工作流」· 三级任务「提交公司战略审批」· tid `7709037467140165430` · 隶属专家 AGT-001, AGT-003 · 状态 ready

## 技能说明

公司战略与年度规划工作流是「公司战略与经营管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖公司级战略从环境扫描、竞争位置评估、方案测算、资源配置到审批提交的全链路决策门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **升级审批路径判定正确** — 识别三项升级触发全触发（三年累计8,420万≥8,000万阈值、首期3,970万≥3,000万阈值、新设境外实体2家），按AR-07取最高层级判定L3董事会终审；指出报送稿拟报战略委员会与权限表不符
2. **境外合规材料清单核验正确** — 12项境外合规材料逐项核验，识别10项有效、C-08泰国FDA已过期、C-04印尼PDPB备案待补两项缺口
3. **审批材料完整性核验正确** — 10项必需材料M-01~M-10全部报送齐备，前置程序节点（章程授权/战略委员会预审/无关联关系声明）齐备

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

- 本地安装：`cp -r xpert-skills/7709037467140165430 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467140165430/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
