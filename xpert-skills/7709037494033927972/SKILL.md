---
name: xpert-7709037494033927972
description: "技术服务与事件响应工作流是「IT服务管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从事件发现与上报、等级判定、影响分析、应急处置到复盘改进的全链路，编排原子Skill并交付可追溯的事件管理交付物。 触发：识别技术事件等级、技术服务与事件响应工作流、IT服务台专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037494033927972"
  s2: "技术服务与事件响应工作流"
  s3: "识别技术事件等级"
  experts: ["AGT-047", "AGT-049"]
  source: xpert-answer-pack
---
# 识别技术事件等级

> 二级工作流「技术服务与事件响应工作流」· 三级任务「识别技术事件等级」· tid `7709037494033927972` · 隶属专家 AGT-047, AGT-049 · 状态 ready

## 技能说明

技术服务与事件响应工作流是「IT服务管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从事件发现与上报、等级判定、影响分析、应急处置到复盘改进的全链路，编排原子Skill并交付可追溯的事件管理交付物。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **事件上报单受理与无效单剔除正确** — 15起原始上报单全部完成受理审核；准确剔除演练1起（INC-CN-2604匹配DRILL-20260112-WMS）及重复上报2起（INC-CN-2608并入2607、INC-CN-2613并入2612），确认有效事件12起且无效单不计入损…
2. **权威实测采信与优惠券资损乘法复算正确** — 放弃附件02一线主观估算，统一采信附件03/04核实指标（CNY口径）；有效12起累计受阻/异常订单1,549笔、受影响GMV ¥441,048.00、直接资损¥77,600.00、影响会员4,660人次
3. **业务影响档（I1~I4）逐单命中判定正确** — 12起有效事件均按「满足任一指标取最高档」准确判定I1~I4：I1 2起（2601/2602）、I2 2起（2606/2607）、I3 5起（2603/2609/2610/2612/2615）、I4 3起（2605/2611/2614）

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

- 本地安装：`cp -r xpert-skills/7709037494033927972 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037494033927972/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
