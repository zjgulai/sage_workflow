---
name: xpert-7709037479512919850
description: " 触发：计算客户回收周期、单位经济性分析工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037479512919850"
  s2: "单位经济性分析工作流"
  s3: "计算客户回收周期"
  experts: ["AGT-003", "AGT-041"]
  source: xpert-answer-pack
---
# 计算客户回收周期

> 二级工作流「单位经济性分析工作流」· 三级任务「计算客户回收周期」· tid `7709037479512919850` · 隶属专家 AGT-003, AGT-041 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **M0净获客补贴投入与单期毛利口径准确** — 按SUB-01/02由附件01与附件02正确复算6套方案标准单期毛利（S01=59/S02=64/S03=57/S04 M0=29续订=57/S05=57/S06=59元）、M0净获客补贴投入（156/176/124/170/184/174…
2. **后续期阶梯续订让利与全口径净补贴复算准确** — 正确区分名义M1~M12续订让利（32/40/180/36/92/62元）与基准留存加权续订让利（25.80/30.60/135.24/25.20/69.60/43.36元），并准确核算全口径基准净补贴总投入（181.80/206.60/2…
3. **基准情景现金流轨迹与线性插值回收期准确** — 按SUB-02/03逐期复算基准情景M0~M12累计净现金流，并用线性插值精确至0.1个月得6套方案基准回收期：S01=2.7月、S02=3.2月、S03=6.0月、S04=5.5月、S05=6.5月、S06=4.6月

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

- 本地安装：`cp -r xpert-skills/7709037479512919850 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037479512919850/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
