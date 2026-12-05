---
name: xpert-7709037414815502122
description: " 触发：定义店铺页面结构、店铺页面运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037414815502122"
  s2: "店铺页面运营工作流"
  s3: "定义店铺页面结构"
  experts: ["AGT-022", "AGT-021"]
  source: xpert-answer-pack
---
# 定义店铺页面结构

> 二级工作流「店铺页面运营工作流」· 三级任务「定义店铺页面结构」· tid `7709037414815502122` · 隶属专家 AGT-022, AGT-021 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **楼层与模块清单完整合规** — 输出F1~F7七个楼层及全部14个模块（F1首屏Banner区3模块/F2品类锚点1模块/F3主会场瀑布流1模块/F4清仓榜单专区2模块/F5库存水位与替代推荐专区3模块/F6清仓规则与FAQ2模块/F7底部悬浮组件2模块），模块类型均在附…
2. **每层转化目标量化明确** — 每个楼层给出可验收的量化转化目标：F1首屏曝光承接100%UV+倒计时曝光≥98%+券领取≥10%；F2锚点CTR≥12%；F3商品CTR≥9.5%且承接≥60%商品点击；F4榜单CTR≥8%；F5即将售罄CTR≥10%+替代卡CTR≥35…
3. **移动端优先约束落实** — 逐条落实PG-03：375px设计基准、首屏核心（Banner+倒计时）≤667px一屏、瀑布流移动端双列、触控热区≥44×44px、全局倒计时唯一、库存水位刷新≤60秒、售罄卡置灰保留坑位、首屏图≤200KB、LCP≤2.5s、PC端12…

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

- 本地安装：`cp -r xpert-skills/7709037414815502122 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037414815502122/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
