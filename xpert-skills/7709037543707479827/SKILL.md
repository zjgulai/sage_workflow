---
name: xpert-7709037543707479827
description: "商品安全事件与召回工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品安全事件从报告接收、证据核验、受影响批次识别到召回范围界定的全链路质量门禁。 触发：识别受影响商品批次、商品安全事件与召回工作流、商品安全专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037543707479827"
  s2: "商品安全事件与召回工作流"
  s3: "识别受影响商品批次"
  experts: ["AGT-018", "AGT-044"]
  source: xpert-answer-pack
---
# 识别受影响商品批次

> 二级工作流「商品安全事件与召回工作流」· 三级任务「识别受影响商品批次」· tid `7709037543707479827` · 隶属专家 AGT-018, AGT-044 · 状态 ready

## 技能说明

商品安全事件与召回工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品安全事件从报告接收、证据核验、受影响批次识别到召回范围界定的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **保守异常时间窗反向确定正确** — 明确窗口为2025-10-17 22:00至2025-10-19 10:30、共36.5h，并说明起点取最近有效校准而非2025-10-18 08:10首次挑战失败
2. **候选批次全集与逐批判定完整** — 覆盖10个候选批次；判定6批受影响、1批窗口前、1批窗口后、2批其他产线，无漏批或虚构批次
3. **边界批次处理正确** — 正确圈定跨起点MF-F2-251017-C（30min）与跨复校点MF-F2-251019-B（150min），并按无罐级拆分证据整批纳入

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

- 本地安装：`cp -r xpert-skills/7709037543707479827 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037543707479827/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
