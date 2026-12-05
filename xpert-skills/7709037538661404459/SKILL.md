---
name: xpert-7709037538661404459
description: "零售损耗与防损工作流是「门店与库存」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖库存损耗事件归集、分类计价、损耗率核算、根因归因到整改建议输出的全链路质量门禁。 触发：监控防损措施效果、零售损耗与防损工作流、防损专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037538661404459"
  s2: "零售损耗与防损工作流"
  s3: "监控防损措施效果"
  experts: ["AGT-017", "AGT-018"]
  source: xpert-answer-pack
---
# 监控防损措施效果

> 二级工作流「零售损耗与防损工作流」· 三级任务「监控防损措施效果」· tid `7709037538661404459` · 隶属专家 AGT-017, AGT-018 · 状态 ready

## 技能说明

零售损耗与防损工作流是「门店与库存」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖库存损耗事件归集、分类计价、损耗率核算、根因归因到整改建议输出的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评估窗口与口径建立完整且正确** — 12家门店均须按各自措施上线日对齐基线期（上线前90天）与评估期（上线日起90天），首尾日计入；期间损耗率=计入损耗÷销售额，四类损耗源互斥、待核实不计入
2. **期间损耗率核算正确** — 24行期间复算全部正确：基线期销售额合计32,100,000.00元、损耗295,600.00元、综合率0.920872%；评估期销售额33,710,000.00元、损耗230,627.00元、综合率0.684150%；期间合计销售65,8…
3. **预警阈值判定正确** — 门店级预警三级分布正确：红色预警3家（D-08评估率0.950000%>0.80%、D-11评估率1.050000%>1.00%、D-12恶化源2个）、黄色预警4家（D-02/D-07评估率超关注线0.60%、D-09恶化源1个、D-10最…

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

- 本地安装：`cp -r xpert-skills/7709037538661404459 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037538661404459/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
