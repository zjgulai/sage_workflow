---
name: xpert-7709037498101649188
description: "门店开业筹备工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新店选址评估、投资预算测算、证照办理、里程碑排期、审批材料编制与开业筹备的全链路管理。 触发：提交门店开业审批、门店开业筹备工作流、门店开发专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037498101649188"
  s2: "门店开业筹备工作流"
  s3: "提交门店开业审批"
  experts: ["AGT-025", "AGT-024"]
  source: xpert-answer-pack
---
# 提交门店开业审批

> 二级工作流「门店开业筹备工作流」· 三级任务「提交门店开业审批」· tid `7709037498101649188` · 隶属专家 AGT-025, AGT-024 · 状态 ready

## 技能说明

门店开业筹备工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新店选址评估、投资预算测算、证照办理、里程碑排期、审批材料编制与开业筹备的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **开业审批规则执行正确** — 4家均按K1~K8逐项判定，共32项；通过22项、未通过10项；建议判定遵循不予→暂缓→有条件→通过优先级，不得跳过规则直接给结论
2. **投资回收测算计算正确** — 投资总额=六项成本合计；年运营费用=月成本合计×12；年净现金流=营业额×毛利率-年运营费用；回收期=投资总额/净现金流；租金占比=月租金×12/营业额
3. **门槛指标逐项核对完整** — 4家×8项=32项判定全部给出通过/未通过；K1~K7各通过3家、K8仅D-01通过；D-02仅K8未过、D-03 K6/K7/K8未过、D-04 K1~K5与K8未过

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

- 本地安装：`cp -r xpert-skills/7709037498101649188 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037498101649188/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
