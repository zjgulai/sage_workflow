---
name: xpert-7709037534776790825
description: "直播场控运营工作流是「直播电商」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖直播场次从商品链接配置、直播中实时监控（流量/转化/内容/异常）到场后复盘归档的全链路场控动作。 触发：监控直播商品转化、直播场控运营工作流、直播场控专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037534776790825"
  s2: "直播场控运营工作流"
  s3: "监控直播商品转化"
  experts: ["AGT-033", "AGT-030"]
  source: xpert-answer-pack
---
# 监控直播商品转化

> 二级工作流「直播场控运营工作流」· 三级任务「监控直播商品转化」· tid `7709037534776790825` · 隶属专家 AGT-033, AGT-030 · 状态 ready

## 技能说明

直播场控运营工作流是「直播电商」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖直播场次从商品链接配置、直播中实时监控（流量/转化/内容/异常）到场后复盘归档的全链路场控动作。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **监控范围与总账勾稽完整** — 覆盖2026-01-16~01-18的6场直播和38条商品×场次记录；明细汇总须等于UV 99,200、曝光342,000、点击14,521、订单1,608、销售1,868件、GMV ¥250,592、退款金额¥9,250
2. **GPM计算与场次分档判定正确** — 按GPM=GMV÷UV×1000计算，并按A首发主推¥3,200、B平台联动¥2,400、C品类承接¥1,800分档目标判定：S1 110.1%达标、S2 82.5%黄色、S3 76.8%红色、S4 110.6%达标、S5 90.1%黄色、…
3. **商品指标分母口径正确** — CTR=点击÷曝光、商品转化率=订单÷点击、退款率=退款金额÷GMV，且GMV未扣退款；至少抽查S2 NP-FD05转化6.90%、S3 NP-SE09转化1.88%、S6 NP-FD05 CTR2.80%、S5场次退款5.47%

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

- 本地安装：`cp -r xpert-skills/7709037534776790825 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037534776790825/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
