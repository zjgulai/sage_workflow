---
name: xpert-7709037528409919268
description: "商品主数据维护工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品主数据从采集、核验、关联到发布前的全生命周期质量门禁。 触发：关联商品类目体系、商品主数据维护工作流、类目运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037528409919268"
  s2: "商品主数据维护工作流"
  s3: "关联商品类目体系"
  experts: ["AGT-045"]
  source: xpert-answer-pack
---
# 关联商品类目体系

> 二级工作流「商品主数据维护工作流」· 三级任务「关联商品类目体系」· tid `7709037528409919268` · 隶属专家 AGT-045 · 状态 ready

## 技能说明

商品主数据维护工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品主数据从采集、核验、关联到发布前的全生命周期质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **跨境差异适配场景与版本口径正确** — 明确本题是既有Amazon US/Amazon EU/TikTok Shop US三站点类目树差异适配，不是新渠道入驻批量映射；只使用CATMAP-2026.03及2026-03-01~2026-12-31生效窗口
2. **映射类型结构复算正确** — 正确区分一对一、一对多、多对一、不支持四类；42个主类目×站点单元中一对一31个、一对多2个、多对一8个、不支持1个；规则行=31+4+8+1=44
3. **硬阻断类目缺陷识别完整** — 识别C1非叶子3行、C2停用节点2行、C6目标站点不支持3行，并给出正确处置：非叶子下沉、停用改replaced_by、不支持取消站点行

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

- 本地安装：`cp -r xpert-skills/7709037528409919268 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037528409919268/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
