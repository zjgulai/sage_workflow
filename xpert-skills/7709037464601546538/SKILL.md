---
name: xpert-7709037464601546538
description: "技术服务与事件响应工作流是「IT服务管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从事件发现与上报、等级判定、影响分析、应急处置到复盘改进的全链路，编排原子Skill并交付可追溯的事件管理交付物。 触发：分析技术事件影响、技术服务与事件响应工作流、技术运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037464601546538"
  s2: "技术服务与事件响应工作流"
  s3: "分析技术事件影响"
  experts: ["AGT-047", "AGT-049"]
  source: xpert-answer-pack
---
# 分析技术事件影响

> 二级工作流「技术服务与事件响应工作流」· 三级任务「分析技术事件影响」· tid `7709037464601546538` · 隶属专家 AGT-047, AGT-049 · 状态 ready

## 技能说明

技术服务与事件响应工作流是「IT服务管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从事件发现与上报、等级判定、影响分析、应急处置到复盘改进的全链路，编排原子Skill并交付可追溯的事件管理交付物。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **R-02核算范围判定与三类剔除正确** — 受理全量9起事件并准确剔除3起：INC-BF-002（演练剔除）、INC-BF-004（非技术归责剔除）、INC-BF-006（重复子事件归口INC-BF-005）；保留6起有效事件（INC-BF-001/003/005/007/008/0…
2. **R-03历史同周日同小时清洗与大促基线构建正确** — 对17个故障小时格从68条W-4~W-1历史样本中剔除10条非正常行（双11脉冲/历史故障/爬虫流量），基于58条正常样本求均值并乘以附件01对应日期段渠道大促系数（1.35~2.40）
3. **R-04逐格受影响时长与R-08零损失边界处理正确** — 准确切片17个故障时间格，累计受影响780分钟=13.00小时；正确识别HR-017（INC-BF-007 23:00-24:00，15min）实绩≥基线为零损失边界格，订单/GMV损失记0但保留15min时长与广告空耗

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

- 本地安装：`cp -r xpert-skills/7709037464601546538 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037464601546538/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
