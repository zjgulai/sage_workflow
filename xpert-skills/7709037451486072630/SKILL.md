---
name: xpert-7709037451486072630
description: " 触发：筛选直播商品货盘、直播策划与排品工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037451486072630"
  s2: "直播策划与排品工作流"
  s3: "筛选直播商品货盘"
  experts: ["AGT-030", "AGT-033"]
  source: xpert-answer-pack
---
# 筛选直播商品货盘

> 二级工作流「直播策划与排品工作流」· 三级任务「筛选直播商品货盘」· tid `7709037451486072630` · 隶属专家 AGT-030, AGT-033 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **筛选规则与口径引用完整** — 准确引用DY-POOL-01~08规则口径：R1~R4四条一票淘汰硬红线（质检/标签、DOS<3.0天、净毛利率低于所属角色底线0%/18%/30%/15%、退货率>18.0%）、五维权重（D1转化20/D2 GPM 25/D3复购20/D…
2. **日播净毛利率与R3底线复算准确** — 按DY-POOL-02公式「单件净毛利=到手价×(1-平台-提成-投流)-采购成本-快递；净毛利率=单件净毛利÷到手价」准确复算全30款，识别C07(-8.89%<0%)、C16(15.56%<18%)、C23(26.16%<30%)、C3…
3. **杭州主仓可用库存与DOS复算准确** — 按「可用库存=实物总库存-未发货锁定预占-安全垫底库存」及「DOS=可用库存÷(近30天销量÷30)」复算，准确识别C06(216÷120=1.80天<3.0)与C16(216÷90=2.40天<3.0)触犯R2，并确认C04(480÷15…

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

- 本地安装：`cp -r xpert-skills/7709037451486072630 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037451486072630/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
