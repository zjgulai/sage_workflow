---
name: xpert-7709037509498408740
description: " 触发：核验订单库存占用、交易异常处理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037509498408740"
  s2: "交易异常处理工作流"
  s3: "核验订单库存占用"
  experts: ["AGT-040", "AGT-037"]
  source: xpert-answer-pack
---
# 核验订单库存占用

> 二级工作流「交易异常处理工作流」· 三级任务「核验订单库存占用」· tid `7709037509498408740` · 隶属专家 AGT-040, AGT-037 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **核验基准与输入规模口径正确** — 正确锁定快照基准2025-12-12 22:00:00 CST与CNY口径；准确识别42笔订单（114件、¥54,726）、48条锁库流水（仅43条占用中计入当前实盘占用，5条历史已释放剔除）及18组仓×SKU；正确应用理论可用总库存=WM…
2. **超时僵尸锁库判定与未超时边界准确** — 严格按INV-02分订单类型阈值（常规>30m、同城达>15m、预售尾款>120m）检出6条超时僵尸锁库（ORD-003/012/021/029/034/036），合计18件、¥5,392；同时准确保留3笔未超时待支付订单（ORD-006 …
3. **孤儿锁库与并发重复锁库识别准确** — 按INV-03检出4条已取消/退款中孤儿锁库（ORD-004/016/026/042），合计10件、¥3,960；按INV-04检出3条并发重复锁库（ORD-005/031/035保留最早主锁库、释放二次锁库），合计9件、¥1,221；汇总…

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

- 本地安装：`cp -r xpert-skills/7709037509498408740 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037509498408740/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
