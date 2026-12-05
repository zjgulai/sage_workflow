---
name: xpert-7709037528410181412
description: " 触发：比较合同版本差异、商业合同与争议工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037528410181412"
  s2: "商业合同与争议工作流"
  s3: "比较合同版本差异"
  experts: ["AGT-043"]
  source: xpert-answer-pack
---
# 比较合同版本差异

> 二级工作流「商业合同与争议工作流」· 三级任务「比较合同版本差异」· tid `7709037528410181412` · 隶属专家 AGT-043 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **三版本全链路比对范围与汇率口径正确** — 准确覆盖4份商业合同（HT-2026-CN-01/CB-02/CN-03/CB-04）×7条款共28条的V1.0→V2.0→V2.5→V3.0全链对比，USD按7.10折算为CNY汇总，组合基准总额=11,767,000.00 CNY
2. **差异六分类汇总与良性回归防误判正确** — 28条最终差异定性分布准确：无差异8条、文字微调7条、显性让步合意7条、显性未决偏离1条（DIFF-25）、隐蔽暗改3条、已协商回退2条；且正确识别DIFF-04与DIFF-19为良性回归V1.0（定性无差异）
3. **隐蔽暗改(Silent Edit)精准识别与轮次定位** — 全部检出3条隐蔽暗改并定位触发轮次：DIFF-10（CB-02 CL-03，Round-1 V2.0漏报批注将损耗免赔0.3%暗改至1.5%并延续至V3）、DIFF-03（CN-01 CL-03，Round-2暗改不良率0.5%→2.0%并…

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

- 本地安装：`cp -r xpert-skills/7709037528410181412 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037528410181412/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
