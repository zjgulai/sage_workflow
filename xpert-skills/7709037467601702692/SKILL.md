---
name: xpert-7709037467601702692
description: " 触发：定义店铺页面结构、店铺页面运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467601702692"
  s2: "店铺页面运营工作流"
  s3: "定义店铺页面结构"
  experts: ["AGT-022", "AGT-021"]
  source: xpert-answer-pack
---
# 定义店铺页面结构

> 二级工作流「店铺页面运营工作流」· 三级任务「定义店铺页面结构」· tid `7709037467601702692` · 隶属专家 AGT-022, AGT-021 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **楼层/模块清单完整且结构合理** — 输出12个楼层，覆盖公告条、Hero轮播、信任认证条、多语言切换器、关税与物流说明、品类导航宫格、商品瀑布流、优惠券弹层、倒计时条、评价墙、FAQ手风琴、页脚合规区；楼层顺序符合公告→信任→合规说明→品类→商品→营销组件→口碑→FAQ→页脚…
2. **每层转化目标可衡量** — 12个楼层均给出量化KPI，如公告条点击率≥6.0%、Hero CTA≥4.2%、关税物流说明展开率≥12%、语言切换使用率≥12%、弹层CTR≥3.5%、倒计时CTR≥2.1%、FAQ展开率≥10%
3. **移动端优先约束落实** — 明确移动端UV 306,000占68%；每楼层给出高度与图片预算；图片分项合计≤1,170KB口径、页面总重≤1,900KB、LCP≤2.5s/CLS≤0.10；触控≥44px、正文≥16px、CTA≥48px、禁止横向滚动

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

- 本地安装：`cp -r xpert-skills/7709037467601702692 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467601702692/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
