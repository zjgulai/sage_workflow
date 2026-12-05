---
name: xpert-7709037413284859689
description: "内部控制与审计工作流是「财务/审计」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖内部控制识别、控制测试、缺陷整改跟踪与审计证据管理的全链路质量门禁。 触发：抽取控制测试样本、内部控制与审计工作流、内部审计经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037413284859689"
  s2: "内部控制与审计工作流"
  s3: "抽取控制测试样本"
  experts: ["AGT-005"]
  source: xpert-answer-pack
---
# 抽取控制测试样本

> 二级工作流「内部控制与审计工作流」· 三级任务「抽取控制测试样本」· tid `7709037413284859689` · 隶属专家 AGT-005 · 状态 ready

## 技能说明

内部控制与审计工作流是「财务/审计」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖内部控制识别、控制测试、缺陷整改跟踪与审计证据管理的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **SM-R01有效总体界定正确** — 按SM-R01剔除"已作废/已撤销"30条后界定有效总体N=900（原始930条）；再按SM-R02/R03拆分：高风险层H=120、常规S1=420/S2=270/S3=90
2. **SM-R02高风险界定与全检正确** — 按"金额≥2000元或风控异常标记=是或新客"命中其一界定高风险层H=120笔并全检（不抽样），H层结论阈值TDR=5%
3. **SM-R03金额分层与层内编号正确** — 常规780笔按金额分层：S1<200元=420、S2 200~1000元=270、S3≥1000元（<2000）=90；各层按（申请日期,退款单号）升序编1基层内序号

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

- 本地安装：`cp -r xpert-skills/7709037413284859689 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037413284859689/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
