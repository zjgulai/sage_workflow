---
name: xpert-7709037435623984932
description: "生成海关申报资料是「关务与贸易合规工作流」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖报关单商品行申报要素编制、申报品名与规格型号规范、监管证件匹配、随附单证套装核对与数据一致性校验的全流程合规管理。 触发：生成海关申报资料、关务与贸易合规工作流、关务专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037435623984932"
  s2: "关务与贸易合规工作流"
  s3: "生成海关申报资料"
  experts: ["AGT-019", "AGT-044"]
  source: xpert-answer-pack
---
# 生成海关申报资料

> 二级工作流「关务与贸易合规工作流」· 三级任务「生成海关申报资料」· tid `7709037435623984932` · 隶属专家 AGT-019, AGT-044 · 状态 ready

## 技能说明

生成海关申报资料是「关务与贸易合规工作流」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖报关单商品行申报要素编制、申报品名与规格型号规范、监管证件匹配、随附单证套装核对与数据一致性校验的全流程合规管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **一票一报与范围完整覆盖** — 对附件01全部8票生成申报资料、附件02全部35行分票SKU明细均生成申报要素行，14个SKU无遗漏、无编造票号或SKU
2. **HS编码与申报品名规范** — 每行HS编码(8位)与申报品名（海关规范名）正确对应附件03要素库；规格型号=BLOOMBABAY+SKU编码+关键规格
3. **单价与货值计算正确** — FOB单价(EUR)=采购成本(USD)×1.26，逐行总价=单价×数量，逐票FOB货值=行合计，8票合计EUR 46,549.93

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

- 本地安装：`cp -r xpert-skills/7709037435623984932 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037435623984932/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
