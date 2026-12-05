---
name: xpert-7709037477776199460
description: " 触发：测算汇率波动影响、跨境价格与汇率工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037477776199460"
  s2: "跨境价格与汇率工作流"
  s3: "测算汇率波动影响"
  experts: ["AGT-026", "AGT-042"]
  source: xpert-answer-pack
---
# 测算汇率波动影响

> 二级工作流「跨境价格与汇率工作流」· 三级任务「测算汇率波动影响」· tid `7709037477776199460` · 隶属专家 AGT-026, AGT-042 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **净收入与三币种成本口径正确** — 按FXR-01/02执行：不含税售价=含税价÷(1+VAT)、佣金=含税价×佣金率、净收入(本币)=含税价×[1/(1+VAT)−佣金率]；总成本合并CNY采购、USD头程与本币尾程
2. **基准汇率与多情景参数准确** — 固定基准汇率EUR/CNY=7.8000、GBP/CNY=9.1500、USD/CNY=7.1000，交叉汇率由基准比值严格推导（EUR/USD=1.098592、GBP/USD=1.288732），五情景S0~S4参数准确
3. **分层毛利底线与清库例外区分** — 严格按FXR-05应用三档底线：常规20%(14单元)、大件引流15%(BB-1000/MB-300/CM-90共6单元)、清库12%(SW-01/BB-Rain共4单元，由附件04库龄>180天占比44%~52%>40%验证)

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

- 本地安装：`cp -r xpert-skills/7709037477776199460 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037477776199460/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
