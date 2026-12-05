---
name: xpert-7709037405282340662
description: " 触发：定义店铺页面结构、店铺页面运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037405282340662"
  s2: "店铺页面运营工作流"
  s3: "定义店铺页面结构"
  experts: ["AGT-022", "AGT-021"]
  source: xpert-answer-pack
---
# 定义店铺页面结构

> 二级工作流「店铺页面运营工作流」· 三级任务「定义店铺页面结构」· tid `7709037405282340662` · 隶属专家 AGT-022, AGT-021 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **8楼层结构定义完整** — 输出F01~F08八个楼层：首屏Hero/核心卖点/场景短视频/规格参数/信任背书/SKU选购/首发权益/FAQ与售后；每层含楼层ID/名称/排序/核心模块/承载组件/转化目标（指标+验收值+设计假设）/移动端优先约束
2. **楼层排序与转化路径正确** — 按「认知（Hero+卖点）→兴趣（场景视频）→信任（规格参数+信任背书）→决策（SKU选购+首发权益）→行动后（FAQ售后）」排序；SKU选购为第6层、位于信任背书之后；首屏Hero一屏内含主视觉+价格+CTA+倒计时
3. **首屏Hero与CTA设计合规** — 首屏一屏完成：9:16竖版主视觉+首发价标签（¥159/¥189+划线价¥219/¥259+立省额）+「立即抢购」CTA+开售倒计时；LCP≤2.5s、主视觉≤500KB、图片懒加载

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

- 本地安装：`cp -r xpert-skills/7709037405282340662 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037405282340662/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
