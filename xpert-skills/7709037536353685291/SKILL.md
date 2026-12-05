---
name: xpert-7709037536353685291
description: " 触发：分析商品销售结构、商品组合规划工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037536353685291"
  s2: "商品组合规划工作流"
  s3: "分析商品销售结构"
  experts: ["AGT-008", "AGT-026"]
  source: xpert-answer-pack
---
# 分析商品销售结构

> 二级工作流「商品组合规划工作流」· 三级任务「分析商品销售结构」· tid `7709037536353685291` · 隶属专家 AGT-008, AGT-026 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **销售明细完整性与指标口径** — 正确识别2,787条SKU×渠道×月销售记录（108 SKU×5渠道×12月仅有销售组合），逐条建立记录级索引，按净销售额=销售额-退货额、销售成本额=销量×成本单价、毛利额=净销售额-销售成本额、客单价=净销售额÷订单数、新客占比=新客订…
2. **八维归集与金额勾稽闭合** — 按SKU、品类、价格带、育儿阶段、渠道、品牌线、生命周期、月份八个维度归集净销售额/销量/订单数/毛利额/退货额/券后实收，保证每一维度各层合计与明细层逐分闭合（差异=0），计数闭合SKU=108、渠道=5、品类=6、价格带=5、育儿阶段=…
3. **品类维度结构与集中度判定** — 按6个品类计算净销售额、结构占比、毛利贡献占比、同比增长与毛利率；正确判定纸尿裤DIP占比31.2786%>30%为结构过度集中，毛利率仅18.23%为高销售低毛利品类，婴幼儿配方奶粉INF毛利率41.24%为利润主力。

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

- 本地安装：`cp -r xpert-skills/7709037536353685291 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037536353685291/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
