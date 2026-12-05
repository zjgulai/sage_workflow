---
name: xpert-7709037410339802899
description: "商业合同与争议工作流是「法务与合规」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商业合同从起草、条款审查、风险识别、签署权限核验、修改谈判到履约争议处理的全生命周期管理。 触发：识别商业合同风险、商业合同与争议工作流、法务专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037410339802899"
  s2: "商业合同与争议工作流"
  s3: "识别商业合同风险"
  experts: ["AGT-043"]
  source: xpert-answer-pack
---
# 识别商业合同风险

> 二级工作流「商业合同与争议工作流」· 三级任务「识别商业合同风险」· tid `7709037410339802899` · 隶属专家 AGT-043 · 状态 ready

## 技能说明

商业合同与争议工作流是「法务与合规」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商业合同从起草、条款审查、风险识别、签署权限核验、修改谈判到履约争议处理的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **规则与合同全量覆盖（120个检查单元）** — 对CT-CN-01~CT-CN-12全部12份合同逐份执行RT-01~RT-10全部10条规则（120个检查单元），准确汇总有效命中73项（高风险20/中风险34/低风险19）、通过42项与不适用免检5项
2. **核心条线免检边界判定（RT-01/RT-02/RT-05）** — 准确识别5个免检边界：RT-01保量条款免检CT-CN-10/CT-CN-12（纯固定买断授权）；RT-02 IP与肖像免检CT-CN-04（纯O2O前置仓供货履约）；RT-05保证金退还免检CT-CN-06/CT-CN-11（保证金与预付…
3. **保量ROI与保证金退还风险判定（RT-01/RT-05）** — RT-01识别3高（CT-CN-01无退费兜底、CT-CN-05含退货毛GMV未剔除且预付不退、CT-CN-07 50万无兜底）与3中（03/06/11仅补播无现金退还）；RT-05识别2高（CT-CN-01退还75工作日>60、CT-CN…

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

- 本地安装：`cp -r xpert-skills/7709037410339802899 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037410339802899/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
