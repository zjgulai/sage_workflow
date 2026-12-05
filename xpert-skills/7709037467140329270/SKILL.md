---
name: xpert-7709037467140329270
description: " 触发：编写商品标题文案、商品内容与合规审核工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467140329270"
  s2: "商品内容与合规审核工作流"
  s3: "编写商品标题文案"
  experts: ["AGT-044", "AGT-022"]
  source: xpert-answer-pack
---
# 编写商品标题文案

> 二级工作流「商品内容与合规审核工作流」· 三级任务「编写商品标题文案」· tid `7709037467140329270` · 隶属专家 AGT-044, AGT-022 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **任务范围与网格闭合** — 必须覆盖8个SKU、US/UK/DE 3个市场、24个商品-市场组合、48条A/B候选、192条目标关键词和384行覆盖判定；48=24×2、192=24×8、384=48×8必须闭合。
2. **标题模板与事实一致性** — A版必须按品牌+核心品类词+件数+材质+尺寸+颜色生成；B版必须按品牌+核心品类词+触感+材质+颜色+件数生成；所有事实词必须来自附件01，不得新增认证、安全、功效或背书宣称。
3. **字符口径与上限边界** — 必须使用LEN的Unicode字符口径，空格、标点、字母、数字、德语变音均计1；不使用LENB字节口径。US/UK上限70，DE上限85；等于上限通过，超过1字符即失败。48条候选均不超限，CA009和CA013为70/70边界判例。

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

- 本地安装：`cp -r xpert-skills/7709037467140329270 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467140329270/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
