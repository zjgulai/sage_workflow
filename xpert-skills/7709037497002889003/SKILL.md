---
name: xpert-7709037497002889003
description: " 触发：配置门店商品范围、门店开业筹备工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037497002889003"
  s2: "门店开业筹备工作流"
  s3: "配置门店商品范围"
  experts: ["AGT-025", "AGT-024"]
  source: xpert-answer-pack
---
# 配置门店商品范围

> 二级工作流「门店开业筹备工作流」· 三级任务「配置门店商品范围」· tid `7709037497002889003` · 隶属专家 AGT-025, AGT-024 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **候选池范围与入选SKU索引完整性** — 正确识别56个候选SKU中48个入选、8个候补，逐SKU使用SKU编号、品类、子类、品牌属性、售价、成本、适配评分、陈列区、动线位置、生命周期日期、清仓参数与证据位置建立索引，无遗漏、无重复、无串项。
2. **季节适配与定价带分级判定** — 按评分门槛80/65/50判定季节适配一致/轻微/重大/阻断，按类目定价带偏离<=10/11-30/>30元判定定价带分级；恰压线判例（65/50/49分、偏离10/30元）判级正确。
3. **生命周期三阶段窗口判定** — 按上架日<=day14、主推日在day15-49且距上架>=7天、退场日在day50-63判定生命周期分级；上架超期为轻微、主推越界或距上架<7天或退场<day50为重大、退场>day63清仓窗口不足7天为阻断。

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

- 本地安装：`cp -r xpert-skills/7709037497002889003 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037497002889003/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
