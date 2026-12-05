---
name: xpert-7709037508730507049
description: " 触发：提交高风险交易复核、交易反欺诈工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037508730507049"
  s2: "交易反欺诈工作流"
  s3: "提交高风险交易复核"
  experts: ["AGT-050", "AGT-044"]
  source: xpert-answer-pack
---
# 提交高风险交易复核

> 二级工作流「交易反欺诈工作流」· 三级任务「提交高风险交易复核」· tid `7709037508730507049` · 隶属专家 AGT-050, AGT-044 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **证据包组装核对正确** — 逐笔核对E1~E6六项证据包：41笔已出结论交易均6/6齐全；3笔待补件=FR-202611-023缺E5支付流水、FR-202611-027缺E6物流信息、FR-202611-037缺E4名单凭证；缺件项不出结论、不计入时效统计
2. **复核时限分级判定正确** — 按URG-01~03分级：紧急12笔（评分≥85或实付≥¥8,000或F5命中）、普通18笔（65≤评分<85）、延迟11笔（评分<65）；SLA=2h/8h/24h自提交复核时间起算
3. **SLA达成核对正确** — 按时29/41=70.7%；分档：紧急8/12=66.7%、普通13/18=72.2%、延迟8/11=72.7%；超时12笔=FR-202611-002/005/009/012（紧急）+FR-202611-013/015/020/022/0…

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

- 本地安装：`cp -r xpert-skills/7709037508730507049 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037508730507049/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
