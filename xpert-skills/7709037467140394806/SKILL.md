---
name: xpert-7709037467140394806
description: "公司战略与年度规划工作流是「公司战略与经营管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖公司级战略从环境扫描、竞争位置评估、方案测算、资源配置到审批提交的全链路决策门禁。 触发：提交公司战略审批、公司战略与年度规划工作流、审批秘书处专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467140394806"
  s2: "公司战略与年度规划工作流"
  s3: "提交公司战略审批"
  experts: ["AGT-001", "AGT-003"]
  source: xpert-answer-pack
---
# 提交公司战略审批

> 二级工作流「公司战略与年度规划工作流」· 三级任务「提交公司战略审批」· tid `7709037467140394806` · 隶属专家 AGT-001, AGT-003 · 状态 ready

## 技能说明

公司战略与年度规划工作流是「公司战略与经营管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖公司级战略从环境扫描、竞争位置评估、方案测算、资源配置到审批提交的全链路决策门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **变更材料完整性核验正确** — 8项变更材料V-01~V-08全部报送齐备，满足VB-02受理前置；V-04测算底稿补正记录完整（2026-07-10首报缺Q3/Q4分季度拆分及测算依据索引→退回→2026-07-17补正报送受理），补正闭环成立
2. **变更类门禁与新批口径差异识别** — 明确本申请属已批计划内预算追加/结构调整的变更类审批，适用VB-01~VB-06变更门禁：须引用原审批文号SJ-2025-119、以原批准总盘4,800万元为基线、按净追加口径分级；不得套用新批战略审批材料清单与全量门禁
3. **净追加金额与占比计算正确** — 净追加=追加合计1,080万−调整回收合计420万=660万；占原批准总盘4,800万比例=13.75%；分季度净追加Q3/Q4各330万；资金覆盖=机动金结余240万+经营结余420万=660万缺口0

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

- 本地安装：`cp -r xpert-skills/7709037467140394806 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467140394806/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
