---
name: xpert-7709037508730965801
description: " 触发：测算汇率波动影响、跨境价格与汇率工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037508730965801"
  s2: "跨境价格与汇率工作流"
  s3: "测算汇率波动影响"
  experts: ["AGT-026", "AGT-042"]
  source: xpert-answer-pack
---
# 测算汇率波动影响

> 二级工作流「跨境价格与汇率工作流」· 三级任务「测算汇率波动影响」· tid `7709037508730965801` · 隶属专家 AGT-026, AGT-042 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **司库资金池口径与标价基准正确** — 严格执行 FX-01/FX-04 口径：核算主体为棉朵BloomBaby 五币种（USD/EUR/GBP/MXN/JPY）集团资金池，全部汇率采用「1单位外币=x CNY」直接标价（JPY为0.0480 CNY/JPY），30天锁汇贴水按年…
2. **自然对冲净敞口与对冲率复算准确** — 正确汇总Q4 23笔应收与16笔应付及12月新增预测，计算分币种自然对冲净敞口（应收总额-应付总额）与自然对冲率（min(应收,应付)÷应收），识别USD高自然对冲率（Q4 73.33% / 12月 82.61%）与MXN/GBP/EUR净…
3. **Q4已实现汇兑损益逐笔复算准确** — 对Q4 11笔已结汇应收按(实际结汇汇率-入账记账汇率)×外币金额逐笔计算已实现汇兑损益，拆清正负贡献，并准确汇总五币种及集团合计已实现损益（-19,425.00 CNY）。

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

- 本地安装：`cp -r xpert-skills/7709037508730965801 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037508730965801/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
