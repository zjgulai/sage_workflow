---
name: xpert-7709037502481878838
description: "推荐搜索算法运营工作流是「平台与算法运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖推荐策略参数配置、召回与排序调优、流量分布分析、模型训练评估与效果监控的全流程算法运营管理。 触发：配置推荐策略参数、推荐搜索算法运营工作流、推荐算法运营"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037502481878838"
  s2: "推荐搜索算法运营工作流"
  s3: "配置推荐策略参数"
  experts: ["AGT-024", "AGT-049"]
  source: xpert-answer-pack
---
# 配置推荐策略参数

> 二级工作流「推荐搜索算法运营工作流」· 三级任务「配置推荐策略参数」· tid `7709037502481878838` · 隶属专家 AGT-024, AGT-049 · 状态 ready

## 技能说明

推荐搜索算法运营工作流是「平台与算法运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖推荐策略参数配置、召回与排序调优、流量分布分析、模型训练评估与效果监控的全流程算法运营管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件02 DIV-01~08为准：3场景×5参数×7组(含BASE)全覆盖；门槛=DIV-03三条件（ILD提升≥0.02∩pCTR降幅≤5%∩pCVR降幅≤5%）；评分=DIV-04公式；择优=通过门槛中score最高；审批=DIV-0…
2. **准入门槛判定正确** — 18候选中通过10/淘汰8：首页淘汰C3(pCTR-7.69%+pCVR-5.88%)/C5(pCTR-5.77%)/C6(ILD+0.01<0.02)；搜索淘汰C3(pCTR-8.70%+pCVR-6.78%)/C5(pCTR-5.43%…
3. **综合评分计算正确** — score=40×ILD+25×类目覆盖率(小数)+20×(1−品牌HHI)+15×(pCVR/现行pCVR)：首页C2=72.36/C4=70.62/C1=66.80/C3=75.72/C5=70.55/C6=63.02；搜索C6=74.…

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

- 本地安装：`cp -r xpert-skills/7709037502481878838 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037502481878838/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
