---
name: xpert-7709037467139378998
description: "商品主数据维护工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品主数据从采集、核验、关联到发布前的全生命周期质量门禁。 触发：核验商品条码唯一性、商品主数据维护工作流、商品主数据专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467139378998"
  s2: "商品主数据维护工作流"
  s3: "核验商品条码唯一性"
  experts: ["AGT-045"]
  source: xpert-answer-pack
---
# 核验商品条码唯一性

> 二级工作流「商品主数据维护工作流」· 三级任务「核验商品条码唯一性」· tid `7709037467139378998` · 隶属专家 AGT-045 · 状态 ready

## 技能说明

商品主数据维护工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品主数据从采集、核验、关联到发布前的全生命周期质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **EAN-13校验位算法正确且可复算** — 明确前12位从左到右权重1,3交替，校验位=(10-(加权和 mod 10)) mod 10；给出行1条码6920314780013加权和77、校验位3；识别行29条码6920314780298正确校验位应为7而实际为8
2. **格式与内部码缺陷计数完整** — 450行中单表格式与校验位缺陷44行，拆分为空条码6、长度非法8、非法字符7、内部码误用5、校验位错误18；说明不得自动补零、不得静默清洗、内部码不得作为销售条码
3. **证据链核验完整** — 识别证据前缀不一致10行、证据缺失4行、证据过期4行，证据链缺陷合计18行；说明格式正确不代表供应商有权使用该条码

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

- 本地安装：`cp -r xpert-skills/7709037467139378998 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467139378998/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
