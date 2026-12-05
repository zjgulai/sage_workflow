---
name: xpert-7709037448730988331
description: " 触发：制定商家合作方案、平台招商工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037448730988331"
  s2: "平台招商工作流"
  s3: "制定商家合作方案"
  experts: ["AGT-024", "AGT-025"]
  source: xpert-answer-pack
---
# 制定商家合作方案

> 二级工作流「平台招商工作流」· 三级任务「制定商家合作方案」· tid `7709037448730988331` · 隶属专家 AGT-024, AGT-025 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **商家画像、SKU供给与输入完整性** — 正确识别泉州童装产业带龙头工厂A（KA-QZ-001）为泉州童装产业带龙头工厂，完整使用24个核心SKU的供货成本、平台售价、GMV权重、退货率、月产能、交期和质量通过率，并复核SKU权重合计100%、加权退货率9.260000%、加权商品…
2. **月度GMV与联合营销实算** — 按3方案×12个月建立36行月度测算，逐月使用无资源基线GMV、联合营销投入、营销增量系数和资源增量GMV计算总GMV，再按加权退货率计算净GMV；标准/资源加持/战略年总GMV分别为1904.68、2786.08、3987.88万元，年净…
3. **资源位库存封顶与不足判例** — 按3方案×12月×5资源生成180条资源明细，逐行比较申请槽位与库存槽位，分配槽位=MIN(申请,库存)，未满足槽位=申请-分配；战略版2026-11首页焦点图、搜索热推、大促海景房各缺1个，共3个缺口，战略版资源满足率98.571400%…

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

- 本地安装：`cp -r xpert-skills/7709037448730988331 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037448730988331/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
