---
name: xpert-7709037491400101686
description: " 触发：评估需求预测误差、需求预测工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037491400101686"
  s2: "需求预测工作流"
  s3: "评估需求预测误差"
  experts: ["AGT-016"]
  source: xpert-answer-pack
---
# 评估需求预测误差

> 二级工作流「需求预测工作流」· 三级任务「评估需求预测误差」· tid `7709037491400101686` · 隶属专家 AGT-016 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评估范围与SKU月度明细完整性** — 正确建立37个SKU、202个SKU-月的评估明细，逐行核对SKU编号、分层、评估月份、上市日期、实际销量、预测销量，无遗漏、无重复、无串项；分层合计为畅销12+长尾17+新品8=37。
2. **可评估月判定与零销量月MAPE处理** — 正确判定可评估月=171个：实际销量>0且非冷启动豁免月；零销量月15个从MAPE剔除；SKU-B17全期零销量MAPE=N/A、SKU-B16四个零销量月剔除后按剩余可评估月评级。
3. **MAPE计算与恰压线误差评级** — 逐SKU按可评估月APE算术平均计算MAPE并评级：优秀10、良好15、待改进6、差1、样本不足2、不适用3；SKU-A01恰10%、SKU-A02恰20%、SKU-A03恰30%按含边界归级，SKU-A10达35%为差。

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

- 本地安装：`cp -r xpert-skills/7709037491400101686 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037491400101686/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
