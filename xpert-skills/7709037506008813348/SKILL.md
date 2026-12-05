---
name: xpert-7709037506008813348
description: "推荐搜索算法运营工作流是「智能算法与数据应用」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖推荐与搜索流量的分布监控、模型效果评估、策略参数配置与训练迭代等原子Skill，交付「可度量、可归因、可干预的流量与模型运营结论」。 触发：分析推荐流量分布、推荐搜索算法运营工作流、算法运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037506008813348"
  s2: "推荐搜索算法运营工作流"
  s3: "分析推荐流量分布"
  experts: ["AGT-024", "AGT-049"]
  source: xpert-answer-pack
---
# 分析推荐流量分布

> 二级工作流「推荐搜索算法运营工作流」· 三级任务「分析推荐流量分布」· tid `7709037506008813348` · 隶属专家 AGT-024, AGT-049 · 状态 ready

## 技能说明

推荐搜索算法运营工作流是「智能算法与数据应用」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖推荐与搜索流量的分布监控、模型效果评估、策略参数配置与训练迭代等原子Skill，交付「可度量、可归因、可干预的流量与模型运营结论」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件02 TR-01为准对附件01全部168行聚合；CTR=点击PV/曝光PV、CVR=下单数/点击PV、RPM=GMV/曝光PV×1000、AOV=GMV/下单数；曝光占比分母=全站曝光108,006,053 PV、GMV占比分母=全站…
2. **人群分布与对标判定正确** — 四人群曝光/GMV占比正确：0-1岁41.23%/48.70%达标、1-3岁35.28%/31.85%达标、孕期9.56%/7.88%低效（曝光+1.56pp超目标8.0%、GMV-0.62pp低于8.5%）、3-6岁13.93%/11.5…
3. **品类分布与集中度正确** — 品类GMV占比：奶粉33.37%、纸尿裤24.25%、玩具16.81%、家居10.51%、喂养10.16%、洗护4.91%；Top3=74.42%、HHI=0.2222判高集中；识别洗护用品为品类长尾（RPM 99.3全品类最低）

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

- 本地安装：`cp -r xpert-skills/7709037506008813348 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037506008813348/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
