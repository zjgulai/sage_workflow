---
name: xpert-7709037467601538852
description: "店铺经营计划工作流是「店铺运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖销售目标拆解、货品结构规划、活动日历制定与目标差异复盘的全周期经营计划管理。 触发：制定店铺活动日历、店铺经营计划工作流、大促运营经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467601538852"
  s2: "店铺经营计划工作流"
  s3: "制定店铺活动日历"
  experts: ["AGT-021", "AGT-001"]
  source: xpert-answer-pack
---
# 制定店铺活动日历

> 二级工作流「店铺经营计划工作流」· 三级任务「制定店铺活动日历」· tid `7709037467601538852` · 隶属专家 AGT-021, AGT-001 · 状态 ready

## 技能说明

店铺经营计划工作流是「店铺运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖销售目标拆解、货品结构规划、活动日历制定与目标差异复盘的全周期经营计划管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **平台大促完整性** — 38/618/双11/双12的12个平台活动×渠道行全部排入，日期窗、渠道、uplift、预算费率与附件01一致，不得改期或漏场
2. **经营基线分解链正确** — 逐渠道使用2025GMV=UV×转化率×客单价，并以流量/转化率/客单价三项增长系数推导2026基线；季节指数合计=12，月度与日基线公式正确
3. **折扣合规审核正确** — BR-07建议折扣28%超过出行装备上限20%而整活动取消；BR-12折扣32%按清仓混合例外上限35%判定合规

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

- 本地安装：`cp -r xpert-skills/7709037467601538852 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467601538852/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
