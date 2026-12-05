---
name: xpert-7709037487876476735
description: "商业内容审编发布工作流是“品牌营销与内容运营”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“内容需求或发布计划到达”启动，编排原子Skill并交付“完成商业内容审编、规则检查与发布执行”。 触发：发布商业内容、商业内容审编发布工作流、品牌内容经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037487876476735"
  s2: "商业内容审编发布工作流"
  s3: "发布商业内容"
  experts: ["AGT-030", "AGT-031"]
  source: xpert-answer-pack
---
# 发布商业内容

> 二级工作流「商业内容审编发布工作流」· 三级任务「发布商业内容」· tid `7709037487876476735` · 隶属专家 AGT-030, AGT-031 · 状态 ready

## 技能说明

商业内容审编发布工作流是“品牌营销与内容运营”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“内容需求或发布计划到达”启动，编排原子Skill并交付“完成商业内容审编、规则检查与发布执行”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **核查范围与处置顺序完整** — 对附件01全部24条任务执行TTS-BF-01 B-01~12核验；同一任务命中多条规则按取消→转人工→补件→顺延→可发布定级，命中规则全部列示
2. **取消类判定准确** — 识别PC-07（FDA approved/cures reflux & colic）、PC-15（treats & heals baby eczema）、PC-23（lindert Neurodermitis garantiert）3条医疗…
3. **转人工判定准确** — 识别PC-05（宣称$19.9≠美区黑五价$21.9）、PC-21（宣称€7.9≠德区黑五价€6.4）价格超差与PC-12（Britain's No.1无销量依据）无据宣称共3条转人工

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

- 本地安装：`cp -r xpert-skills/7709037487876476735 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037487876476735/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
