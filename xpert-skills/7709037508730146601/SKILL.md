---
name: xpert-7709037508730146601
description: "商品质量标准工作流是\"商品与货品\"域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品质量要求从法规映射、指标定义、阈值设定到发布与修订的全生命周期质量标准管理。 触发：识别商品质量风险、商品质量标准工作流、质量经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037508730146601"
  s2: "商品质量标准工作流"
  s3: "识别商品质量风险"
  experts: ["AGT-018"]
  source: xpert-answer-pack
---
# 识别商品质量风险

> 二级工作流「商品质量标准工作流」· 三级任务「识别商品质量风险」· tid `7709037508730146601` · 隶属专家 AGT-018 · 状态 ready

## 技能说明

商品质量标准工作流是"商品与货品"域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品质量要求从法规映射、指标定义、阈值设定到发布与修订的全生命周期质量标准管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评估范围界定正确** — 按QR-101对附件01全部12家供应商逐一给出处置：10家高危品类在供纳入评估（完成评级9家+数据不足1家）+2家排除（WC-01润泽日化、TY-01乐搭玩具，非高危品类）
2. **来料质量指标计算与趋势上调** — 来料不合格率=Σ不合格批次/Σ来料批次（附件02窗口汇总）；分级：≥3%高、1.5~3%中、<1.5%低；趋势恶化=近3月不合格率-前3月不合格率≥1.0pp且近3月不合格≥2批→上调一级
3. **客诉质量指标与集中爆发判定** — 关联客诉率=供货SKU质量客诉数合计/销量合计；倍数=关联客诉率/高危品类整体客诉率基准0.806%（Σ客诉3176/Σ销量394235）；分级：>2.0高、1.2~2.0中、≤1.2低；单月客诉≥窗口总量40%且唯一峰值→上调一级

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

- 本地安装：`cp -r xpert-skills/7709037508730146601 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037508730146601/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
