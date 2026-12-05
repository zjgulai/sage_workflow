---
name: xpert-7709037425340190500
description: "交易反欺诈工作流是“平台运营与风控”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖交易特征工程（金额偏离/频率/名单/地理/支付/历史行为）、风险评分计算、阈值分级到处置动作输出的全链路质量门禁。 触发：提取交易风险特征、交易反欺诈工作流、交易风控专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037425340190500"
  s2: "交易反欺诈工作流"
  s3: "提取交易风险特征"
  experts: ["AGT-050", "AGT-044"]
  source: xpert-answer-pack
---
# 提取交易风险特征

> 二级工作流「交易反欺诈工作流」· 三级任务「提取交易风险特征」· tid `7709037425340190500` · 隶属专家 AGT-050, AGT-044 · 状态 ready

## 技能说明

交易反欺诈工作流是“平台运营与风控”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖交易特征工程（金额偏离/频率/名单/地理/支付/历史行为）、风险评分计算、阈值分级到处置动作输出的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **特征判定覆盖完整** — 对全部234笔交易逐笔判定F1~F10十项特征：F1商品实付>3×类目常规期中位数（纸尿裤204/奶粉804/辅食135/洗护117/玩具168/出行装备387）、F2买家当日累计>¥2,000、F3近24h订单≥5、F4凌晨时段00:00…
2. **边界判定严格按公式** — 开闭区间按公式原文：商品实付恰=3×类目中位数不触发F1、当日累计恰¥2,000不触发F2、近24h订单恰4不触发/恰5触发F3、凌晨单恰2不触发/恰3触发F4且须00:00~05:59时段（05:59触发/06:00不触发）、异地金额恰¥…
3. **风险评分计算正确** — risk_score=Σ命中特征权重（F1=20/F2=15/F3=25/F4=10/F5=30/F6=10/F7=15/F8=15/F9=20/F10=15）封顶100；示例：F5+F9+F1=70、F5+F8+F9+F7=80、F1+F…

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

- 本地安装：`cp -r xpert-skills/7709037425340190500 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037425340190500/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
