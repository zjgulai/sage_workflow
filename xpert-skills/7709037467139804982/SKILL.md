---
name: xpert-7709037467139804982
description: " 触发：配置门店商品范围、门店开业筹备工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467139804982"
  s2: "门店开业筹备工作流"
  s3: "配置门店商品范围"
  experts: ["AGT-025", "AGT-024"]
  source: xpert-answer-pack
---
# 配置门店商品范围

> 二级工作流「门店开业筹备工作流」· 三级任务「配置门店商品范围」· tid `7709037467139804982` · 隶属专家 AGT-025, AGT-024 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **SKU池范围与索引完整性** — 正确识别总部SKU主数据池共480个SKU、8个品类，逐条使用SKU编码、品类、子类、品牌层级、供货价、零售价、毛利率、周转天数、履约方式、状态、季节、下放标记、收银适配、月销量与证据位置建立索引，无遗漏、无重复、无串项。
2. **六项入选规则执行与剔除原因** — 正确识别入选391个、剔除89个；剔除原因分布：状态17、履约17、季节16、毛利16、价格13、周转12；每个SKU最多命中一条剔除规则。
3. **品类配比核验与缺口识别** — 正确计算8品类入选SKU数与实际占比，目标SKU数按配比×入选总数最大余数法取整合计391；判定缺口品类3个（纸尿裤与湿巾、喂养用品、婴童洗护）、超额品类3个、达标2个，偏差阈值±2pp。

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

- 本地安装：`cp -r xpert-skills/7709037467139804982 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467139804982/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
