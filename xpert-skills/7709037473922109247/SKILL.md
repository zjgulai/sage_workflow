---
name: xpert-7709037473922109247
description: "商业内容审编发布工作流是“品牌营销与内容运营”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“内容需求或发布计划到达”启动，编排原子Skill并交付“完成商业内容审编、规则检查与发布执行”。 触发：编辑内容脚本结构、商业内容审编发布工作流、品牌内容经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037473922109247"
  s2: "商业内容审编发布工作流"
  s3: "编辑内容脚本结构"
  experts: ["AGT-030", "AGT-031"]
  source: xpert-answer-pack
---
# 编辑内容脚本结构

> 二级工作流「商业内容审编发布工作流」· 三级任务「编辑内容脚本结构」· tid `7709037473922109247` · 隶属专家 AGT-030, AGT-031 · 状态 ready

## 技能说明

商业内容审编发布工作流是“品牌营销与内容运营”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“内容需求或发布计划到达”启动，编排原子Skill并交付“完成商业内容审编、规则检查与发布执行”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评审范围与规约口径完整** — 对附件01全部18稿（3投放位×6稿、115个分镜）执行D-01~D-06六维评分+R-03红线检查；明确词表按脚本语言选中英文版、判定为不区分大小写子串匹配
2. **钩子与卖点结构判定准确** — D-01按首镜钩子词命中10+新品词5+首镜时长≤3s/≤5s/>5s档5/2/0；D-02按五要素3分/个+顺序(齐全且钩≤痛≤演≤卖≤CTA非递减5/逆序2/缺要素0)+卖点镜数5/3/1/0+首卖点≤10s/≤15s/>15s档5/4…
3. **演示/参数/CTA子项判定准确** — D-03演示镜≥2/=1/0得9/6/0、参数镜≥2/=1/0得6/3/0；D-04末2镜CTA都中9/仅末镜5/仅倒2镜3/无0，利益点词命中CTA镜再+6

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

- 本地安装：`cp -r xpert-skills/7709037473922109247 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037473922109247/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
