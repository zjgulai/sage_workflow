---
name: xpert-7709037405202157353
description: " 触发：评估数据处理合法性、消费者与数据合规工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037405202157353"
  s2: "消费者与数据合规工作流"
  s3: "评估数据处理合法性"
  experts: ["AGT-044", "AGT-043"]
  source: xpert-answer-pack
---
# 评估数据处理合法性

> 二级工作流「消费者与数据合规工作流」· 三级任务「评估数据处理合法性」· tid `7709037405202157353` · 隶属专家 AGT-044, AGT-043 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评估对象总量与模块拆分正确** — 对附件01全部20条处理项逐条评估（PF-01~PF-20），模块拆分=朵朵圈UGC 12条+附近宝妈定位8条
2. **法律依据判定与产品主张纠正正确** — 按LGR-02映射判定20条依据=合同履行5/法定义务2/合法利益2/同意2/单独同意7/无合法基础2；纠正产品主张不一致10条
3. **敏感个人信息与单独同意要件判定** — 识别敏感个人信息处理项10条（PF-03/07/10/12/13/14/17/18/19/20）；须单独同意项7条；PF-07按法定义务处理但须严格保护措施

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

- 本地安装：`cp -r xpert-skills/7709037405202157353 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037405202157353/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
