---
name: xpert-7709037529601691455
description: " 触发：检验业务控制执行、内部控制与审计工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037529601691455"
  s2: "内部控制与审计工作流"
  s3: "检验业务控制执行"
  experts: ["AGT-005"]
  source: xpert-answer-pack
---
# 检验业务控制执行

> 二级工作流「内部控制与审计工作流」· 三级任务「检验业务控制执行」· tid `7709037529601691455` · 隶属专家 AGT-005 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **抽样方案与置信度口径正确** — 总体N=8640/5280/3200/2240（合计13280），样本n=80/70/100/80（合计330），等距抽样k=108/76/32/28、起点序号37/12/8/21；置信度95%、可容忍偏差率5%、零偏差最小样本量n0=59…
2. **CTRL-P01优惠券核销测试完整** — 80笔样本全测，识别4笔不符：满2000减500券用于1299元订单门槛不足（差异-500）、同笔叠加两张店铺券应仅核销面额最大者（-50）、纸尿裤品类券跨品类核销（-30）、12-10使用已过期预售券（-50）；差异净额-630元、单笔最…
3. **CTRL-P02满减叠加测试正确** — 70笔样本全测，识别2笔不符：899元订单店铺满减命中满800减120档实按满500减50档（实付多收70元）、1198元订单平台跨店满减命中满1000减150档未叠加（实付多收150元）；差异净额+220元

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

- 本地安装：`cp -r xpert-skills/7709037529601691455 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037529601691455/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
