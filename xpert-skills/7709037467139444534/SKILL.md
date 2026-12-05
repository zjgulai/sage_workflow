---
name: xpert-7709037467139444534
description: "需求预测工作流是“需求计划、库存与补货”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“滚动计划周期或需求事件到达”启动，编排原子Skill并交付“形成可解释需求预测基线与调整值”。 触发：识别商品需求异常、需求预测工作流、需求计划师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467139444534"
  s2: "需求预测工作流"
  s3: "识别商品需求异常"
  experts: ["AGT-016"]
  source: xpert-answer-pack
---
# 识别商品需求异常

> 二级工作流「需求预测工作流」· 三级任务「识别商品需求异常」· tid `7709037467139444534` · 隶属专家 AGT-016 · 状态 ready

## 技能说明

需求预测工作流是“需求计划、库存与补货”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“滚动计划周期或需求事件到达”启动，编排原子Skill并交付“形成可解释需求预测基线与调整值”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **基线复算与评估口径正确** — 20SKU×6评估月=120单元格全部评估；有效评估100（基线≥3个月）、无基线20；基线=评估月前连续6个自然月且忽略上架前空白
2. **三类异常识别完整且类型正确** — 候选异常15项：突增8、突降4、断货错位3；SKU-02/10突增、SKU-05/07/13突降、SKU-09/16/20断货错位定位准确
3. **断货优先级与断货错位判定正确** — 断货检查先于突增/突降；SKU-09断货31天销量0归断货错位（代理比0.90确认）、SKU-16断货12天部分月（0.65疑似）、SKU-20断货30天需求同步下滑（0.40误报）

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

- 本地安装：`cp -r xpert-skills/7709037467139444534 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467139444534/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
