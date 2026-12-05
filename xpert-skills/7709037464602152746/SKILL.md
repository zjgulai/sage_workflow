---
name: xpert-7709037464602152746
description: " 触发：核验内容商业信息、商业内容审编发布工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037464602152746"
  s2: "商业内容审编发布工作流"
  s3: "核验内容商业信息"
  experts: ["AGT-030", "AGT-031"]
  source: xpert-answer-pack
---
# 核验内容商业信息

> 二级工作流「商业内容审编发布工作流」· 三级任务「核验内容商业信息」· tid `7709037464602152746` · 隶属专家 AGT-030, AGT-031 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **完整执行BI-001~010全量核验** — 对附件01全部31条内容逐条按规则判定，输出严重失实/信息偏差/准确/无需比对四档，判定计数=严重失实7/信息偏差9/准确10/无需比对5，适用核验样本=26
2. **严重失实样本全识别** — 7条严重失实（C-02/C-05/C-08/C-11/C-14/C-19/C-26）全部命中：价格虚报1条、医疗化功效宣称3条、机制量级与门槛错误2条、适用人群错误1条
3. **信息偏差样本分类准确** — 9条信息偏差全部正确：机制限制条件遗漏3条（C-03/C-20/C-23）、价格表述不精确与绝对化2条（C-01/C-10）、名称版本缺失1条（C-07）、规格信息不全1条（C-16）、折扣口径错误1条（C-27）、时间档期错位1条（C-1…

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

- 本地安装：`cp -r xpert-skills/7709037464602152746 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037464602152746/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
