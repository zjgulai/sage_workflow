---
name: xpert-7709037488292089654
description: " 触发：定义内容效果指标、内容选题与排期工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488292089654"
  s2: "内容选题与排期工作流"
  s3: "定义内容效果指标"
  experts: ["AGT-030"]
  source: xpert-answer-pack
---
# 定义内容效果指标

> 二级工作流「内容选题与排期工作流」· 三级任务「定义内容效果指标」· tid `7709037488292089654` · 隶属专家 AGT-030 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **指标树结构完整** — 建立根指标=内容归因成交GMV+曝光/互动/完播/转化/留存/口碑六层指标树，33项指标层级归属正确，覆盖场景要求的全部指标域
2. **口径定义准确完整** — 每项指标给出计算口径（分子÷分母）；关键口径正确：互动=点赞+收藏+评论+分享(+公众号在看单列)、完播分母=视频曝光量、小红书仅视频笔记计入、CTR点击定义分渠道、归因窗分渠道7/14/30日
3. **数据源与归因窗口标注** — 每项指标标注数据源（平台后台/电商归因后台/NLP舆情/财务台账）与归因窗口（当期统计/分渠道7日/14日/30日/30日回访窗）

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

- 本地安装：`cp -r xpert-skills/7709037488292089654 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488292089654/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
