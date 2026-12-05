---
name: xpert-7709037534777954089
description: " 触发：创建商品主数据、商品主数据维护工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037534777954089"
  s2: "商品主数据维护工作流"
  s3: "创建商品主数据"
  experts: ["AGT-045"]
  source: xpert-answer-pack
---
# 创建商品主数据

> 二级工作流「商品主数据维护工作流」· 三级任务「创建商品主数据」· tid `7709037534777954089` · 隶属专家 AGT-045 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **模板契约与EAN-13算法正确** — 明确模板版本V2026.04、必填列、SKU格式、价格/日期类型校验；写出EAN-13前12位奇位权重1、偶位权重3、校验位=(10-加权和 mod 10) mod 10；能用6974100000984复算加权和86、校验位4
2. **预校验通过与隔离计数正确** — 120行输入中109行通过、11行预校验隔离；输入分布24/20/22/18/22/14正确；15条非阻断警告中13条在通过行、2条在隔离行；隔离行不得写入MDM暂存区
3. **11条预校验隔离行错误码与处置正确** — 逐行列出DP-007校验位、DP-013文件内重复EAN、FM-006缺配方注册号、FM-014非叶子类目、FD-009缺配料表、FD-018快照冲突6973001180085、WC-004缺备案编号、WC-011生效窗倒置、TY-006条…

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

- 本地安装：`cp -r xpert-skills/7709037534777954089 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037534777954089/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
