---
name: xpert-7709037541705404179
description: "单位经济性分析工作流是「经营分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖单位经济指标口径定义、分渠道/分客群价值测算、获客成本对比与预算决策支持的全流程分析。 触发：定义单位经济性口径、单位经济性分析工作流、经营分析师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037541705404179"
  s2: "单位经济性分析工作流"
  s3: "定义单位经济性口径"
  experts: ["AGT-003", "AGT-041"]
  source: xpert-answer-pack
---
# 定义单位经济性口径

> 二级工作流「单位经济性分析工作流」· 三级任务「定义单位经济性口径」· tid `7709037541705404179` · 隶属专家 AGT-003, AGT-041 · 状态 ready

## 技能说明

单位经济性分析工作流是「经营分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖单位经济指标口径定义、分渠道/分客群价值测算、获客成本对比与预算决策支持的全流程分析。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **8项直播UE指标口径定义完整准确** — 完整定义LV-01~LV-08共8项直播UE指标（核销净GMV、CM1毛利率、单均CM2、场次单均CM3、达人综合佣金率、结算净ROI、盈亏平衡阈值、新客真实CAC），明确公式、分子分母、数据源与T+1/T+15时点
2. **15条多方冲突识别与裁决准确** — 对附件02 CF-01~CF-15共15条运营、商务、财务三方冲突逐条裁决为「采纳/合并/废止」，给出统一标准并明示废止的旧口径
3. **分子分母同口径校验与F_ad=0边界处理** — 未发秒退1,392单不计发货快递与运费险；单均CM2/CM3分母用核销净单数8,664单；CAC剔除3,534单老客；LV-2511-16(F_ad=0)旧支付ROI记N/A不伪造极值；汇总比率采用分子之和/分母之和加权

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

- 本地安装：`cp -r xpert-skills/7709037541705404179 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037541705404179/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
