---
name: xpert-7709037467139575606
description: "推荐搜索算法运营工作流是「平台与算法运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖推荐策略参数配置、召回与排序调优、流量分布分析、模型训练评估与效果监控的全流程算法运营管理。 触发：分析推荐流量分布、推荐搜索算法运营工作流、推荐算法运营"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467139575606"
  s2: "推荐搜索算法运营工作流"
  s3: "分析推荐流量分布"
  experts: ["AGT-024", "AGT-049"]
  source: xpert-answer-pack
---
# 分析推荐流量分布

> 二级工作流「推荐搜索算法运营工作流」· 三级任务「分析推荐流量分布」· tid `7709037467139575606` · 隶属专家 AGT-024, AGT-049 · 状态 ready

## 技能说明

推荐搜索算法运营工作流是「平台与算法运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖推荐策略参数配置、召回与排序调优、流量分布分析、模型训练评估与效果监控的全流程算法运营管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件02 TF-01~05为准：统计周期2025-11-28~12-02美东ET；CTR=点击/曝光、加购率=加购/点击、CVR=订单/点击、AOV=GMV/订单；时段层T1~T6按附件03小时映射；入口占比分母=周三入口合计、层占比分母…
2. **入口漏斗计算正确** — 首页546,000/CTR4.97%/CVR6.76%/AOV$35.00/占比50.44%；搜索242,100/5.34%/8.63%/$23.00/22.36%；详情页294,420/4.80%/7.28%/$31.00/27.20%；…
3. **时段分层汇总正确** — T1凌晨109,722(10.14% +2.14pp)/CTR3.49%/CVR5.90%；T2早间59,823(5.53% -2.47pp)；T3日间493,414(45.58% +11.58pp)/GMV$57,707(47.39%)；…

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

- 本地安装：`cp -r xpert-skills/7709037467139575606 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467139575606/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
