---
name: xpert-7709037517752651539
description: " 触发：核验内容商业信息、商业内容审编发布工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037517752651539"
  s2: "商业内容审编发布工作流"
  s3: "核验内容商业信息"
  experts: ["AGT-030", "AGT-031"]
  source: xpert-answer-pack
---
# 核验内容商业信息

> 二级工作流「商业内容审编发布工作流」· 三级任务「核验内容商业信息」· tid `7709037517752651539` · 隶属专家 AGT-030, AGT-031 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **完整执行CC-001~010全量核验** — 对附件01全部30条内容逐条按规则判定，输出严重违规/表述不当/合规/不适用四档，判定计数=严重违规8/表述不当9/合规10/不适用3，适用核验样本=27
2. **严重违规样本全识别** — 8条严重违规（CC-02/CC-05/CC-08/CC-11/CC-14/CC-18/CC-22/CC-26）全部命中：编造竞品缺陷与数据失实5条、贬损性表述2条、攀附混淆1条
3. **贬损性表述与广告法13条边界** — 贬损判定正确：CC-05烂脸神器+勾兑失实、CC-22吊打所有大牌群体贬损判严重违规；CC-23不值这个价贬损修辞未达侮辱判表述不当；客观差异陈述（CC-12/CC-15/CC-25）不判贬损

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

- 本地安装：`cp -r xpert-skills/7709037517752651539 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037517752651539/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
