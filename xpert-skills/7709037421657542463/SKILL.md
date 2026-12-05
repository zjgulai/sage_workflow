---
name: xpert-7709037421657542463
description: " 触发：配置商品价格库存、商品上架发布工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037421657542463"
  s2: "商品上架发布工作流"
  s3: "配置商品价格库存"
  experts: ["AGT-022", "AGT-021"]
  source: xpert-answer-pack
---
# 配置商品价格库存

> 二级工作流「商品上架发布工作流」· 三级任务「配置商品价格库存」· tid `7709037421657542463` · 隶属专家 AGT-022, AGT-021 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **新品上新批次范围与SKU台账完整性** — 正确识别常态上新批次XS-2026Q2（非大促专项）、上新执行期2026-04-01至2026-06-30共91天、42个SKU、7个品类、5个仓、210个SKU×仓单元格，逐SKU建立编码、品名、品类、成本价、竞品中位价、对标系数、采购数…
2. **三价决策定价公式与唯一取值规则** — 逐SKU正确计算V_bench=ROUND(竞品中位价×对标系数,2)、V_min=CEILING(成本÷(1-毛利率下限),0.01)、V_add=ROUND(成本×(1+成本加成率),2)，最终售价P=MAX(V_bench,V_min…
3. **定价三态判定与加成率判定带** — 按加成率=(P-成本)÷成本对照品类判定带[0.55×加成参考率,1.60×加成参考率]判定：对标价≥底价且加成率在带内判竞品对标生效；对标价<底价判毛利率约束触发并取底价；加成率越界判加成率越界-待复核；对标价=底价恰压线按对标生效。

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

- 本地安装：`cp -r xpert-skills/7709037421657542463 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037421657542463/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
