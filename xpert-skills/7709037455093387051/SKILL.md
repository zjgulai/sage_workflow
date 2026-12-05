---
name: xpert-7709037455093387051
description: " 触发：计算单笔订单贡献、单位经济性分析工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037455093387051"
  s2: "单位经济性分析工作流"
  s3: "计算单笔订单贡献"
  experts: ["AGT-003", "AGT-041"]
  source: xpert-answer-pack
---
# 计算单笔订单贡献

> 二级工作流「单位经济性分析工作流」· 三级任务「计算单笔订单贡献」· tid `7709037455093387051` · 隶属专家 AGT-003, AGT-041 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **核算口径与固变边界正确** — 严格执行附件05 CM-01~06口径：纯CNY计算，区分平台补贴回补与商家让利，O05仅退款净收入归0但发出COGS与履约照计，O15部分退货按留存件计COGS且专项整新¥14计入CM2，剔除总部研发/行政/仓租/底薪等期间固定费用。
2. **有效净收入与CM1复算准确** — 24单有效商品净收入与单笔有效净收入合计均¥5,678.00（单均¥236.58），CM1合计¥1,929.80（单均¥80.41）；逐单净收入与CM1（含O05=-31.20、O09=127.50、O15=83.80）可由附件01数量×附…
3. **履约成本归集与CM2复算准确** — 按渠道佣金+支付率（天猫/抖音5.6%、京东6.6%、拼多多3.1%、小程序0.6%）及附件03云仓包材、向上取整快递首续重、偏远/大件附加费与运费险逆向分摊计算，24单CM2合计¥1,023.25（单均¥42.64），O09快递¥116.…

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

- 本地安装：`cp -r xpert-skills/7709037455093387051 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037455093387051/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
