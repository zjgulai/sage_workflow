---
name: xpert-7709037514233761577
description: " 触发：评估设施安全等级、设施与作业安全治理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037514233761577"
  s2: "设施与作业安全治理工作流"
  s3: "评估设施安全等级"
  experts: ["AGT-050", "AGT-018"]
  source: xpert-answer-pack
---
# 评估设施安全等级

> 二级工作流「设施与作业安全治理工作流」· 三级任务「评估设施安全等级」· tid `7709037514233761577` · 隶属专家 AGT-050, AGT-018 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评估范围与法规口径正确** — 明确评估基准日2026-11-20、投用目标日2026-12-15、正式投用2027-01-15；核查范围=32项（消防8/温控冷链8/危化与特种设备8/结构土建与电气8）；列明消防法、GB 55037、GB 50140、GB 31654、…
2. **法规符合性核查统计正确** — 汇总32项核查判定=符合22、部分符合5、不符合5；不符合缺陷分级=较大3项（F-04/C-03/H-02）、一般2项（C-07/S-02）、重大0；含部分符合缺陷合计较大4项、一般6项
3. **缺陷分级判据适用正确** — 对10个缺陷项逐项给出缺陷分级：不符合-较大=F-04（疏散距离38.5m超30m限值）、C-03（冷藏B区仅1个温度测点）、H-02（氨探测器6/9台覆盖率67%）；不符合-一般=C-07（演练未做）、S-02（防雷报告过期）；部分符合-…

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

- 本地安装：`cp -r xpert-skills/7709037514233761577 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037514233761577/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
