---
name: xpert-7709037381387849508
description: " 触发：核验客户身份一致性、客户分层与画像工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037381387849508"
  s2: "客户分层与画像工作流"
  s3: "核验客户身份一致性"
  experts: ["AGT-034", "AGT-006"]
  source: xpert-answer-pack
---
# 核验客户身份一致性

> 二级工作流「客户分层与画像工作流」· 三级任务「核验客户身份一致性」· tid `7709037381387849508` · 隶属专家 AGT-034, AGT-006 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **证据权重与口径正确** — 正确引用IDM-01五维权重（设备30/手机25/地址20/支付15/IP10）与IDM-02分档取值；地址相似度公式=同小区0.30+同楼栋0.25+同门牌0.25+收件人一致度×0.20，簇内取最大值
2. **逐簇总分复算准确** — 8个簇总分正确：C1=90、C2=67、C3=57、C4=5、C5=60、C6=51、C7=10、C8=90；每维得分与附件明细一致
3. **置信度分级与硬规则路径正确** — 先按IDM-03得出分数档位（≥75确认/50-74疑似/<50独立），再逐簇检查硬规则；明确C1/C8分数确认，C2/C3/C5/C6疑似，C4/C7独立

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

- 本地安装：`cp -r xpert-skills/7709037381387849508 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037381387849508/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
