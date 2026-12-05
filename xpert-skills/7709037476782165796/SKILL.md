---
name: xpert-7709037476782165796
description: "交易反欺诈工作流是“平台运营与风控”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖交易特征工程（金额偏离/频率/名单/地理/支付/历史行为）、风险评分计算、阈值分级到处置动作输出的全链路质量门禁。 触发：提取交易风险特征、交易反欺诈工作流、交易风控专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037476782165796"
  s2: "交易反欺诈工作流"
  s3: "提取交易风险特征"
  experts: ["AGT-050", "AGT-044"]
  source: xpert-answer-pack
---
# 提取交易风险特征

> 二级工作流「交易反欺诈工作流」· 三级任务「提取交易风险特征」· tid `7709037476782165796` · 隶属专家 AGT-050, AGT-044 · 状态 ready

## 技能说明

交易反欺诈工作流是“平台运营与风控”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖交易特征工程（金额偏离/频率/名单/地理/支付/历史行为）、风险评分计算、阈值分级到处置动作输出的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **特征判定覆盖完整** — 对全部206笔交易逐笔判定F1~F12十二项特征：F1实付>3×活动基线（396/1206/264/354/576/2115）、F2 orders_24h按日期分档（11-01~11-09≥5、峰值日11-10~11-11≥8）、F3注册<…
2. **活动基线与峰值日口径正确** — F1金额偏离按3×类目大促活动基线中位数判定（纸尿裤396/奶粉1206/辅食264/洗护354/玩具576/出行装备2115），不得用日常基线（3×日常中位数）；F2阈值按交易日期分档：常规大促日（11-01~11-09）orders_2…
3. **名单版本时点与匹配规则正确** — F5名单命中=IP∈IP黑名单（当时生效版本）或设备∈设备黑名单或卡BIN前6位∈可疑段前缀，按订单时间戳匹配V1(10-25起)/V2(11-06起)/V3(11-10起)生效版本、只增不减；F8=收货国∈高风险国ISO-2静态名单且实付…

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

- 本地安装：`cp -r xpert-skills/7709037476782165796 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037476782165796/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
