---
name: xpert-7709037384164708150
description: " 触发：更新商品主数据、商品主数据维护工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037384164708150"
  s2: "商品主数据维护工作流"
  s3: "更新商品主数据"
  experts: ["AGT-045"]
  source: xpert-answer-pack
---
# 更新商品主数据

> 二级工作流「商品主数据维护工作流」· 三级任务「更新商品主数据」· tid `7709037384164708150` · 隶属专家 AGT-045 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **供应商维度范围与任务边界正确** — 明确本任务只做供应商信息变更批量更新，覆盖6家供应商128个SKU候选行；供应商分布28/22/26/18/20/14且合计128；明确不做类目迁移、不重映射属性模板、不调整前台类目树
2. **EAN-13/GTIN校验与基线勾稽正确** — 按EAN-13校验位算法复核条码，识别126行有效、2行校验位错误；说明128行基线版本均为V12.3，下游投影为PIM/OMS/WMS/POS四类；错误条码不得随批写入
3. **批量预检与错误隔离数量正确** — 128行候选中115行通过、13行隔离；隔离构成为GTIN错误2、证照范围不覆盖5、续期证据缺失3、生命周期状态不允许2、促销冻结窗口冲突1，合计13；隔离行保持V12.3并可修复重入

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

- 本地安装：`cp -r xpert-skills/7709037384164708150 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037384164708150/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
