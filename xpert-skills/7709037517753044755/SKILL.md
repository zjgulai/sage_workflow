---
name: xpert-7709037517753044755
description: "指标体系与经营看板工作流是「经营管理与数据分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖经营指标从定义、口径登记、血缘梳理、看板配置到版本发布的全生命周期质量门禁。 触发：梳理经营指标血缘、指标体系与经营看板工作流、指标治理专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037517753044755"
  s2: "指标体系与经营看板工作流"
  s3: "梳理经营指标血缘"
  experts: ["AGT-045", "AGT-003"]
  source: xpert-answer-pack
---
# 梳理经营指标血缘

> 二级工作流「指标体系与经营看板工作流」· 三级任务「梳理经营指标血缘」· tid `7709037517753044755` · 隶属专家 AGT-045, AGT-003 · 状态 ready

## 技能说明

指标体系与经营看板工作流是「经营管理与数据分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖经营指标从定义、口径登记、血缘梳理、看板配置到版本发布的全生命周期质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **权威真值(GT)与核心指标重算正确** — 按R-01~R-08复算出2025-07外部新客队列去重会员30人、90天复购14人、90天复购率46.7%（14/30）、90天净实付¥13,562.30、LTV_90D ¥452.08/人
2. **BP-01跨端ID未打通定位与合并完整** — 按R-02（UnionID优先→归一化mobile→企微桥接BR-01~04）合并M23~M30及M31共9对跨端账户；准确计量BI 7月分身+4人及丢失8名跨端复购（含8/9月净额¥1,687.00）、CRM漏M25/26/29/30分身…
3. **BP-02部分退单及POS退单未剔除定位正确** — 识别全部6笔已退款部分退货/价保退差合计¥272.90（POS离线4笔¥228.00 + 小程序2笔¥44.90）；准确区分BI队列漏扣5笔¥243.90与CRM漏扣POS队列内3笔¥199.00；确认2笔全额退¥938.90已剔除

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

- 本地安装：`cp -r xpert-skills/7709037517753044755 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037517753044755/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
