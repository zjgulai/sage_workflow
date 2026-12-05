---
name: xpert-7709037461355188009
description: "推荐搜索算法运营工作流是「智能算法与数据应用」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖推荐与搜索流量的分布监控、模型效果评估、策略参数配置与训练迭代等原子Skill，交付「可度量、可归因、可干预的流量与模型运营结论」。 触发：监控推荐模型漂移、推荐搜索算法运营工作流、算法运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037461355188009"
  s2: "推荐搜索算法运营工作流"
  s3: "监控推荐模型漂移"
  experts: ["AGT-024", "AGT-049"]
  source: xpert-answer-pack
---
# 监控推荐模型漂移

> 二级工作流「推荐搜索算法运营工作流」· 三级任务「监控推荐模型漂移」· tid `7709037461355188009` · 隶属专家 AGT-024, AGT-049 · 状态 ready

## 技能说明

推荐搜索算法运营工作流是「智能算法与数据应用」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖推荐与搜索流量的分布监控、模型效果评估、策略参数配置与训练迭代等原子Skill，交付「可度量、可归因、可干预的流量与模型运营结论」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **PSI计算与MDF-01分级正确** — 5项特征PSI全部正确：用户活跃度分层0.0171、曝光商品价格带0.1275、曝光商品类目分布0.1285、商家层级曝光占比0.0312、流量位曝光占比0.0703；分级=价格带与类目分布0.10~0.25判L1显著漂移关注，其余3项<0…
2. **MDF-02单桶兜底判定正确** — 逐桶核查并识别FEED曝光占比34.42%→42.20%(+7.78pp)、头部商家48%→55%(+7.0pp)达≥7pp阈值各触发L1，且说明该规则不受PSI<0.10分级限制；新店-6.0pp、PDP-6.31pp未达不触发
3. **漂移分桶定位与归因方向** — 指出价格带<$15档24%→40%(+16pp)、纸尿裤19.21%→28.59%(+9.38pp)、奶粉13.71%→17.84%(+4.13pp)上升，服饰-3.60pp、孕产-3.91pp、健康监测-2.02pp下降，并与秒杀低价引流…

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

- 本地安装：`cp -r xpert-skills/7709037461355188009 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037461355188009/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
