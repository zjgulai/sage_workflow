---
name: xpert-7709037488170635044
description: " 触发：关闭商家经营权限、商家清退工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488170635044"
  s2: "商家清退工作流"
  s3: "关闭商家经营权限"
  experts: ["AGT-024", "AGT-027"]
  source: xpert-answer-pack
---
# 关闭商家经营权限

> 二级工作流「商家清退工作流」· 三级任务「关闭商家经营权限」· tid `7709037488170635044` · 隶属专家 AGT-024, AGT-027 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **批次范围与执行索引完整性** — 正确识别2026-Q1清退执行权限关闭批次共36个商家，强制清退、协商退出、违规累积清退各12个；逐商家核对店铺编号、审批单号、订单清零、结算清零、在售商品数、权限账号数和API密钥数，无遗漏、无重复、无串项。
2. **商品下架与店铺冻结核验准确性** — 正确识别商品下架关闭35个商家：首次成功33个、重试成功2个、失败未关闭1个；店铺冻结关闭34个商家：首次成功33个、重试成功1个、回滚失败1个、阻断未执行1个。
3. **权限回收与API密钥吊销核验准确性** — 正确识别权限回收关闭33个商家：首次成功32个、重试成功1个、失败未关闭1个、阻断未执行2个；API密钥吊销关闭31个商家：首次成功30个、重试成功1个、失败未关闭1个、已回滚1个、阻断未执行3个。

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

- 本地安装：`cp -r xpert-skills/7709037488170635044 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488170635044/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
