---
name: xpert-7709037526644854547
description: "计算跨境申报价值是「关务与贸易合规工作流」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖成交价格审查、运保费分摊、协助费用与样品估价、币制换算、申报价值核定与留痕复核的全流程合规管理。 触发：计算跨境申报价值、关务与贸易合规工作流、关务专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037526644854547"
  s2: "关务与贸易合规工作流"
  s3: "计算跨境申报价值"
  experts: ["AGT-019", "AGT-044"]
  source: xpert-answer-pack
---
# 计算跨境申报价值

> 二级工作流「关务与贸易合规工作流」· 三级任务「计算跨境申报价值」· tid `7709037526644854547` · 隶属专家 AGT-019, AGT-044 · 状态 ready

## 技能说明

计算跨境申报价值是「关务与贸易合规工作流」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖成交价格审查、运保费分摊、协助费用与样品估价、币制换算、申报价值核定与留痕复核的全流程合规管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **申报价值口径与关联关系识别** — 明确出口申报价值按FOB口径核定（CIF须扣运保费，V-01/V-02），并识别买卖双方为全资母子公司的特殊经济关系、成交价格法须先经V-04价格测试
2. **关联价格测试执行正确** — 对13个调拨行逐一计算差异率=(调拨价-第三方价)/第三方价并判定：BB-1000 -9.23%与CS-200 +6.90%不通过改按第三方价130.00/87.00核定，TK-100 -5.00%边界通过，其余10行接受调拨价
3. **运保费分摊计算正确** — 运保费合计=运费2,850.00+保费65.37=2,915.37（保费按发票CIF 21,790.00×0.3%实付），按各行核定CIF货值占核定CIF总额21,826.00的比例分摊，行级保留2位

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

- 本地安装：`cp -r xpert-skills/7709037526644854547 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037526644854547/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
