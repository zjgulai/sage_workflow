---
name: xpert-7709037491399380790
description: " 触发：识别异常交易模式、交易反欺诈工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037491399380790"
  s2: "交易反欺诈工作流"
  s3: "识别异常交易模式"
  experts: ["AGT-050", "AGT-044"]
  source: xpert-answer-pack
---
# 识别异常交易模式

> 二级工作流「交易反欺诈工作流」· 三级任务「识别异常交易模式」· tid `7709037491399380790` · 隶属专家 AGT-050, AGT-044 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **五类模式识别覆盖完整** — 识别出盗刷/羊毛党/刷单/账号接管/恶意退款五类模式；盗刷按支付卡指纹聚类出2簇（CARD-4402-8891/7734各3账号）、羊毛党1簇23账号、刷单1簇28账号、账号接管5簇（A01-A05逐案）、恶意退款4簇（R01-R03单点+…
2. **规则轨判定准确** — 按附件02规则库逐簇评估且命中规则与实际特征一致：盗刷命中R-QB-01/02/03（卡指纹≥3账号、新号高客单、BIN省与收货省不一致）；羊毛党命中R-YM-01~05全5条；刷单命中R-SD-01~03；账号接管命中R-ZH-01~04…
3. **统计轨判据执行正确** — 按附件02统计判据库在明细上重算并给出计算值vs阈值：频率（同卡24h峰值/同设备24h账号数/同IP段7天账号数/凌晨占比/注册跨度）、金额（实付>P95占比/接管首单vs历史最高/优惠率）、设备/IP聚集（设备聚集度/新设备首现/异地I…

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

- 本地安装：`cp -r xpert-skills/7709037491399380790 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037491399380790/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
