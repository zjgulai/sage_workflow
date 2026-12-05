---
name: xpert-7709037531722977078
description: "推荐搜索算法运营工作流是「智能算法与数据应用」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖推荐与搜索流量的分布监控、模型效果评估、策略参数配置与训练迭代等原子Skill，交付「可度量、可归因、可干预的流量与模型运营结论」。 触发：训练推荐排序模型、推荐搜索算法运营工作流、算法运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037531722977078"
  s2: "推荐搜索算法运营工作流"
  s3: "训练推荐排序模型"
  experts: ["AGT-024", "AGT-049"]
  source: xpert-answer-pack
---
# 训练推荐排序模型

> 二级工作流「推荐搜索算法运营工作流」· 三级任务「训练推荐排序模型」· tid `7709037531722977078` · 隶属专家 AGT-024, AGT-049 · 状态 ready

## 技能说明

推荐搜索算法运营工作流是「智能算法与数据应用」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖推荐与搜索流量的分布监控、模型效果评估、策略参数配置与训练迭代等原子Skill，交付「可度量、可归因、可干预的流量与模型运营结论」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **样本窗口聚合正确** — 训练窗口（11-28~12-02）曝光128,373,994/点击10,729,119/加购1,549,153/下单646,757/GMV $30,798,336.58，CTR=8.36%/加购率14.44%/CVR=6.03%；验证窗口（…
2. **时间切分与口径合规** — 按S-02执行：train=11-28~12-02、valid=12-03~12-04不重叠，11-08~11-27旧窗口已由v2025.12.05消费不入训练；验证集不做负采样
3. **负采样验算正确** — 未点击样本=117,644,875；k=6→未点击保留19,607,479、训练集总规模30,336,598、点击正样本率35.37%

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

- 本地安装：`cp -r xpert-skills/7709037531722977078 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037531722977078/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
