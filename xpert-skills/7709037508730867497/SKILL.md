---
name: xpert-7709037508730867497
description: "推荐搜索算法运营工作流是「平台与算法运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖推荐策略参数配置、召回与排序调优、流量分布分析、模型训练评估与效果监控的全流程算法运营管理。 触发：训练推荐排序模型、推荐搜索算法运营工作流、推荐算法运营"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037508730867497"
  s2: "推荐搜索算法运营工作流"
  s3: "训练推荐排序模型"
  experts: ["AGT-024", "AGT-049"]
  source: xpert-answer-pack
---
# 训练推荐排序模型

> 二级工作流「推荐搜索算法运营工作流」· 三级任务「训练推荐排序模型」· tid `7709037508730867497` · 隶属专家 AGT-024, AGT-049 · 状态 ready

## 技能说明

推荐搜索算法运营工作流是「平台与算法运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖推荐策略参数配置、召回与排序调优、流量分布分析、模型训练评估与效果监控的全流程算法运营管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件04 EV-01~06为准：验证集360条(36用户×10候选)；AUC=pooled(rel≥1)、GAUC=用户内AUC有效用户均值、NDCG@K=指数增益(2^grade−1)分级0-3、HR@K=grade≥2命中用户占比(分…
2. **样本构造体检正确（SN-01~05）** — 五项全过：去重率3.00%（486,000→471,420）≤5%；正样本率7.09%（33,420/471,420）∈[3%,15%]；负:正=4.00:1（133,680:33,420）∈[3:1,5:1]→训练集167,100条；训练…
3. **特征筛选正确（FT-01~04）** — 12候选→9入集：item_7d_ctr剔除（PSI0.31>0.25，双11/黑五漂移）、user_reg_days剔除（IV0.011<0.02）、item_future_14d_sales剔除（泄漏黑名单）；入集含v4.1新增anch…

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

- 本地安装：`cp -r xpert-skills/7709037508730867497 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037508730867497/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
