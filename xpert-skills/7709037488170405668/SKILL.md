---
name: xpert-7709037488170405668
description: "品类战略规划工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖品类机会识别、市场吸引力评估、能力匹配判断、增长机会分级与投入优先级排序的全链路决策门禁。 触发：识别品类增长机会、品类战略规划工作流、品类经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488170405668"
  s2: "品类战略规划工作流"
  s3: "识别品类增长机会"
  experts: ["AGT-008", "AGT-007"]
  source: xpert-answer-pack
---
# 识别品类增长机会

> 二级工作流「品类战略规划工作流」· 三级任务「识别品类增长机会」· tid `7709037488170405668` · 隶属专家 AGT-008, AGT-007 · 状态 ready

## 技能说明

品类战略规划工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖品类机会识别、市场吸引力评估、能力匹配判断、增长机会分级与投入优先级排序的全链路决策门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **R-01四场域历史基线自下而上聚合准确** — 正确从附件01共40条品类×场域原始记录汇总出2025全盘总销量321,320件、总GMV ¥8,901.94万、总毛利¥4,328.13万（加权毛利率48.62%、客单¥277.04元），并正确分拆SH-S01(¥2,267.62万)、C…
2. **R-02市场吸引力四维分段评分准确** — 依据附件02原始容量、2026增速、行业毛利、CR3与搜索势能增速，严格按R-02分段表算出规模/增速/毛利/竞争势能分并按0.25/0.30/0.25/0.20加权得出10品类市场吸引力得分（均值3.81分）
3. **R-03基础能力匹配度四维评分准确** — 综合Sheet2聚合实绩与附件03供应链、齐码率、BA体验、礼盒BOM、O2O履约及资质指标，按0.25等权算得基础能力匹配分（均值3.87分）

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

- 本地安装：`cp -r xpert-skills/7709037488170405668 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488170405668/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
