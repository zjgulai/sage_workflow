---
name: xpert-7709037494033436452
description: " 触发：分析达人受众匹配度、达人筛选与合作工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037494033436452"
  s2: "达人筛选与合作工作流"
  s3: "分析达人受众匹配度"
  experts: ["AGT-033"]
  source: xpert-answer-pack
---
# 分析达人受众匹配度

> 二级工作流「达人筛选与合作工作流」· 三级任务「分析达人受众匹配度」· tid `7709037494033436452` · 隶属专家 AGT-033 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **达人×细分人群匹配矩阵与cov联合分布** — 输出20×8=160格cov覆盖度矩阵及cov合计/可达容量上限/r1；cov为该达人粉丝中属于该细分人群（育儿阶段×年龄段互斥组合）的联合占比，满足各达人目标阶段边际、核心年龄边际与非负约束
2. **六维指标公式正确性** — r1=Σcov÷可达容量上限封顶1；r2=min(1,25-39岁占比合计÷0.83)；r3=min(1,一线+新一线占比÷0.65)；r4=Σmin(消费力分布,品牌基准)；r5=min(1,母婴好物标签占比÷0.32)；r6=1-Σ(竞…
3. **加权匹配分与合作分层** — W=0.40×r1+0.12×(r2+r3+r4+r5+r6)保留4位小数；S≥0.89/A≥0.82/B≥0.75/C级以下，阈值判定为闭区间；分层人数S5/A7/B5/C3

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

- 本地安装：`cp -r xpert-skills/7709037494033436452 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037494033436452/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
