---
name: xpert-7709037488291090230
description: " 触发：识别订单异常类型、交易异常处理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488291090230"
  s2: "交易异常处理工作流"
  s3: "识别订单异常类型"
  experts: ["AGT-040", "AGT-037"]
  source: xpert-answer-pack
---
# 识别订单异常类型

> 二级工作流「交易异常处理工作流」· 三级任务「识别订单异常类型」· tid `7709037488291090230` · 隶属专家 AGT-040, AGT-037 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **多币种USD统一折算口径准确** — 严格按附件05 ANO-10汇率基准（USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41）将Amazon EU(DE)的EUR订单与Mercado Libre MX的MXN订单折算为USD（round(原币×汇率/…
2. **正常误报订单与真实异常分离准确** — 准确识别60笔中真实异常48笔（80.0%）与正常误报12笔（20.0%），完整覆盖5类豁免误报：高客单风控分<80（ORD-XM-001/002/003）、双份购买确认（ORD-XM-005/011/012）、48h在途调拨补齐（ORD-…
3. **六类异常规则(ANO-01~06)逐单判定准确** — 按ANO-01~06精准判定每类异常的总命中频次（含复合次因）：E01=9次、E02=11次、E03=9次、E04=10次、E05=8次、E06=12次（合计59次命中），且纠正6笔OMS初筛错标类型的真实异常订单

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

- 本地安装：`cp -r xpert-skills/7709037488291090230 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488291090230/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
