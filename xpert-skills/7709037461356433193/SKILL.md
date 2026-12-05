---
name: xpert-7709037461356433193
description: "门店促销执行工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店促销方案解析、规则配置、执行监控、折扣合规核查与促销复盘的全链路管理。 触发：解析门店促销规则、门店促销执行工作流、促销执行专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037461356433193"
  s2: "门店促销执行工作流"
  s3: "解析门店促销规则"
  experts: ["AGT-026", "AGT-025"]
  source: xpert-answer-pack
---
# 解析门店促销规则

> 二级工作流「门店促销执行工作流」· 三级任务「解析门店促销规则」· tid `7709037461356433193` · 隶属专家 AGT-026, AGT-025 · 状态 ready

## 技能说明

门店促销执行工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店促销方案解析、规则配置、执行监控、折扣合规核查与促销复盘的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **条款全覆盖解析完整（C-01~16→原子规则，CP-01~09逐券）** — C-01~16全部条款被解析为原子规则，9张券逐张拆为独立参数行，每券按PAR-01字段（门槛/优惠/封顶/双窗/核销时点/范围/限领/费用分摊/叠加组）完整落地
2. **券参数明细解析正确** — 9张券参数与方案一致：满300减40/满600减100/新客满99减30/旗舰满200减25/尿裤满199减30/奶粉满500减60/洗护满150减20/棉品85折封顶60/会员日9折封顶80；双窗、限领、总量、费用分摊（CP-07品牌方5…
3. **门槛口径正确（PAR-04/C-05）** — 券门槛按适用范围内商品吊牌价合计判定（券前口径）：含在促/会员商品吊牌价、不含赠品与运费、清仓品剔除；保底剔除行后须重判门槛，塌陷则整券不可用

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

- 本地安装：`cp -r xpert-skills/7709037461356433193 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037461356433193/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
