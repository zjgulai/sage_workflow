---
name: xpert-7709037538660732715
description: " 触发：划分经销商经营层级、经销商经营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037538660732715"
  s2: "经销商经营工作流"
  s3: "划分经销商经营层级"
  experts: ["AGT-025"]
  source: xpert-answer-pack
---
# 划分经销商经营层级

> 二级工作流「经销商经营工作流」· 三级任务「划分经销商经营层级」· tid `7709037538660732715` · 隶属专家 AGT-025 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **经销商池与指标台账完整性** — 正确识别12家在营经销商、6大区域、8项评估指标；逐家使用经销商编码、名称、区域、合作年限、上期层级/评分与本期8项指标原始字段建立索引，无遗漏、无重复、无串项；上期层级与上期评分作为历史输入事实，不参与本期计分。
2. **指标口径换算与计分公式执行** — 正确执行8项指标原值换算：增长率=（本期-上期）÷上期、毛利额=本期销售额×毛利率、终端覆盖率=在营终端÷协议目标、库存周转率=销售成本÷平均库存（（期初+期末）÷2）、价格合规率=1-违规÷巡检、回款及时率=按时回款÷应回款、数据质量率=…
3. **加权综合评分与恰压线判定** — 综合评分=ROUND(Σ8项指标得分×对应权重,2)，权重合计100%（销售规模15%/增长10%/毛利15%/覆盖15%/周转10%/价格10%/回款15%/数据10%）；恰压线判例正确归属：D01恰=85.00入战略、D03恰=75.0…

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

- 本地安装：`cp -r xpert-skills/7709037538660732715 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037538660732715/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
