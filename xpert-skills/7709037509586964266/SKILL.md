---
name: xpert-7709037509586964266
description: "品牌定位与传播规划工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖品牌定位与心智目标设定、传播渠道策略规划、品牌认知差距诊断、传播内容与预算执行、效果复盘的全链路管理。 触发：分析品牌认知差距、品牌定位与传播规划工作流、品牌营销经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037509586964266"
  s2: "品牌定位与传播规划工作流"
  s3: "分析品牌认知差距"
  experts: ["AGT-029"]
  source: xpert-answer-pack
---
# 分析品牌认知差距

> 二级工作流「品牌定位与传播规划工作流」· 三级任务「分析品牌认知差距」· tid `7709037509586964266` · 隶属专家 AGT-029 · 状态 ready

## 技能说明

品牌定位与传播规划工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖品牌定位与心智目标设定、传播渠道策略规划、品牌认知差距诊断、传播内容与预算执行、效果复盘的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **零基线认知测绘口径正确** — 必须明确本题是东南亚进入前零基线诊断；45个单元=3国×3类受众×5属性；9面板样本量426人；不得做历史趋势、同比或衰退判断
2. **样本可靠性与校准后认知复算正确** — 每个单元须由联想人数/样本量得到原始联想率，按≥60/45-59/30-44/<30四档乘1.00/0.95/0.90/0.85，再扣偏差罚分
3. **跨文化偏差量化正确** — 偏差罚分须由语义偏移+情境误配除以品牌提及量计算，乘30pp并以8pp封顶；高/中/低严重度阈值一致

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

- 本地安装：`cp -r xpert-skills/7709037509586964266 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037509586964266/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
