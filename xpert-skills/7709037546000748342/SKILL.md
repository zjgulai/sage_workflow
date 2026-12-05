---
name: xpert-7709037546000748342
description: "组织与零售人力规划工作流是「人力资源」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖组织编制、能力评估、需求预测、人力供给与成本测算的全周期管理。 触发：分析组织能力缺口、组织与零售人力规划工作流、HRBP"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037546000748342"
  s2: "组织与零售人力规划工作流"
  s3: "分析组织能力缺口"
  experts: ["AGT-004"]
  source: xpert-answer-pack
---
# 分析组织能力缺口

> 二级工作流「组织与零售人力规划工作流」· 三级任务「分析组织能力缺口」· tid `7709037546000748342` · 隶属专家 AGT-004 · 状态 ready

## 技能说明

组织与零售人力规划工作流是「人力资源」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖组织编制、能力评估、需求预测、人力供给与成本测算的全周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **R-01岗位能力得分聚合与样本清洗正确** — 严格使用附件02「主管校准分」聚合30岗×4项=120项得分（不采信自评分），并将3名试用期「待补评」员工（POS-05/16/26各1人）剔除分母，有效参评总人数=101人；同时点明AI能力自评虚高+0.53级（全量+0.22级）
2. **R-02场景Uplift应用与5.0级上限截断正确** — 正确关联附件03 Uplift_A与Uplift_B，分别核算场景A、场景B及双场景并发有效需求，并严格执行MIN(5.0, ...)封顶截断（场景B触发1项、并发触发2项：POS-25 CAP-09与POS-30 CAP-01）
3. **R-03能力缺口值与短板不抵消判定正确** — 按Gap=有效需求-当前得分及0.25/0.80/1.50定档；按短板不抵消原则AVG(MAX(0,Gap))与Max_Gap判定岗位等级；识别并发下5项能力盈余(Gap<=-0.50)内部讲师池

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

- 本地安装：`cp -r xpert-skills/7709037546000748342 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037546000748342/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
