---
name: xpert-7709037476782051108
description: "商品安全事件与召回工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖安全事件核验、召回分级、范围界定、成本估算、审批提交与监管通报的全链路管理。 触发：核验商品安全事件、商品安全事件与召回工作流、质量法规专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037476782051108"
  s2: "商品安全事件与召回工作流"
  s3: "核验商品安全事件"
  experts: ["AGT-018", "AGT-044"]
  source: xpert-answer-pack
---
# 核验商品安全事件

> 二级工作流「商品安全事件与召回工作流」· 三级任务「核验商品安全事件」· tid `7709037476782051108` · 隶属专家 AGT-018, AGT-044 · 状态 ready

## 技能说明

商品安全事件与召回工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖安全事件核验、召回分级、范围界定、成本估算、审批提交与监管通报的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **线索三态甄别准确** — 将68条线索核定为属实42、无效16、待核实10，并说明仅属实线索进入聚集统计
2. **症状交叉与健康线索口径** — 给出红疹32（属实24/无效5/待核实3）、过敏14（9/2/3）、漏尿15（9/4/2）、其他7（0/5/2），并识别有效健康线索33=红疹24+过敏9
3. **聚集率计算正确** — 用统计窗销量180,850片归一化，计算33条有效健康线索=1.82/万片，为基线0.78/万片的2.3倍，判聚集率阳性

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

- 本地安装：`cp -r xpert-skills/7709037476782051108 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037476782051108/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
