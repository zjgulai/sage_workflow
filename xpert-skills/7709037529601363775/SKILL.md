---
name: xpert-7709037529601363775
description: " 触发：验证店铺页面链路、店铺页面运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037529601363775"
  s2: "店铺页面运营工作流"
  s3: "验证店铺页面链路"
  experts: ["AGT-022", "AGT-021"]
  source: xpert-answer-pack
---
# 验证店铺页面链路

> 二级工作流「店铺页面运营工作流」· 三级任务「验证店铺页面链路」· tid `7709037529601363775` · 隶属专家 AGT-022, AGT-021 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **页面楼层与资源清单完整** — 覆盖8个业务楼层+1个页面级公共组件，逐层给出转化目标、移动端优先约束、图片/JS/动态接口数；合计图片71张、JS 15个、动态接口14个；首屏楼层F1~F5合计图片31张（占43.7%）、JS 7个（占46.7%）、接口7个（占50.0…
2. **负载模型计算正确** — 计划PV=峰值QPS×平均QPS系数×持续时长：SCN-A 90,000、SCN-B 2,520,000、SCN-C 1,080,000、SCN-D 1,620,000PV；实测88,400/2,441,000/1,052,000/1,54…
3. **页面加载性能判定正确** — 对照验收阈值P75首屏≤2,500ms、LCP P75≤3,000ms、TTI P75≤4,000ms、页面错误率≤0.5%：SCN-A（首屏1,850ms）与SCN-B（首屏2,420ms、错误率0.28%）通过；SCN-C不达标（首屏4…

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

- 本地安装：`cp -r xpert-skills/7709037529601363775 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037529601363775/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
