---
name: xpert-7709037451486793526
description: " 触发：核验经销商价格执行、经销商经营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037451486793526"
  s2: "经销商经营工作流"
  s3: "核验经销商价格执行"
  experts: ["AGT-025"]
  source: xpert-answer-pack
---
# 核验经销商价格执行

> 二级工作流「经销商经营工作流」· 三级任务「核验经销商价格执行」· tid `7709037451486793526` · 隶属专家 AGT-025 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **价格执行核验范围与采集台账完整性** — 正确识别本核验期2026-04-01至2026-06-30共91天、8家经销商、10个SKU、3个价格执行渠道，价格执行记录共240条，逐条使用单据号、SKU、渠道、经销商、八类价格字段、核验销量、证据编号/来源/采集日期/核验方式/复核人…
2. **八类价格口径与实际到手价核算** — 正确执行八类价格口径：授权价盘价、最低零售价为全渠道统一政策价；平台电商到手价=平台挂牌价-优惠券金额-满减金额、直播专享到手价=直播专享价、经销商门店到手价=发票成交价，非本渠道适用字段记0.00；逐条计算价盘偏离率=（到手价-授权价盘价…
3. **低价违规判定与恰压线边界处理** — 判定低价违规：实际到手价<最低零售价判违规，到手价恰=最低零售价判合规（恰压线低档）；低价违规32条，覆盖HZD02×BB-C01恰=84.00元合规、TJD02×BB-F02恰=63.99元违规两类边界。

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

- 本地安装：`cp -r xpert-skills/7709037451486793526 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037451486793526/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
