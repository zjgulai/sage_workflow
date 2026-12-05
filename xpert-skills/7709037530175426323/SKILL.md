---
name: xpert-7709037530175426323
description: "推荐搜索算法运营工作流是「平台与算法运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖推荐策略参数配置、召回与排序调优、流量分布分析、模型训练评估与效果监控的全流程算法运营管理。 触发：配置推荐策略参数、推荐搜索算法运营工作流、推荐算法运营"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037530175426323"
  s2: "推荐搜索算法运营工作流"
  s3: "配置推荐策略参数"
  experts: ["AGT-024", "AGT-049"]
  source: xpert-answer-pack
---
# 配置推荐策略参数

> 二级工作流「推荐搜索算法运营工作流」· 三级任务「配置推荐策略参数」· tid `7709037530175426323` · 隶属专家 AGT-024, AGT-049 · 状态 ready

## 技能说明

推荐搜索算法运营工作流是「平台与算法运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖推荐策略参数配置、召回与排序调优、流量分布分析、模型训练评估与效果监控的全流程算法运营管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件02 CFG-01~08为准：5场景×13参数全覆盖；八项特征权重和=1.0000；参数范围按CFG-02；审批按CFG-06（非权重>±20%/权重>±0.10）；指令按附件03 I-01~06
2. **权重归一化计算正确** — 首页click0.2875/cvr0.2396/div0.1437/fresh0.0767/margin0.0671/disc0.0575/pband0.0479/ptag0.0800；搜索.3635/.1723/.0766/.0957/.…
3. **非权重参数配置正确** — promo_boost：1.4/1.3/1.3/1.6/1.5；discount_floor：0.15/0.15/0.15/0.10/0.15；boost_cap：0.50/0.45/0.45/0.55/0.45；price_window全…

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

- 本地安装：`cp -r xpert-skills/7709037530175426323 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037530175426323/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
