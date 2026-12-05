---
name: xpert-7709037506008698660
description: " 触发：验证店铺页面链路、店铺页面运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037506008698660"
  s2: "店铺页面运营工作流"
  s3: "验证店铺页面链路"
  experts: ["AGT-022", "AGT-021"]
  source: xpert-answer-pack
---
# 验证店铺页面链路

> 二级工作流「店铺页面运营工作流」· 三级任务「验证店铺页面链路」· tid `7709037506008698660` · 隶属专家 AGT-022, AGT-021 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **页面地图与链路清单完整性** — 识别12个标准页面（首页/品类/商详/活动/购物车/结算/收银台/支付结果/会员/客服/搜索/领券）及其42个楼层、113个模块、表单与支付入口标记；28条跳转边覆盖黄金交易链路与支线且起点终点闭合；10个表单、5种支付入口；标注平台端适配…
2. **功能用例矩阵展开正确** — 跳转用例=28边×6渠道=168条、表单用例=10表单×6渠道=60条、支付用例=5方式×6渠道=30条，功能合计258条且移动端/PC端各129条；每条用例有端×渠道跳转载体与可判定断言点
3. **跨端链路验证设计** — 扫码支付9条=3个PC端×3个移动端矩阵+分享落地3条；断言二维码有效期内生成、移动端确认支付、PC端结果页轮询回跳为支付成功、UTM/渠道参数透传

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

- 本地安装：`cp -r xpert-skills/7709037506008698660 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037506008698660/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
