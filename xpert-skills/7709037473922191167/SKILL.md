---
name: xpert-7709037473922191167
description: "消费者与数据合规工作流是「消费者权益与数据合规」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖个人信息处理活动识别、用户授权核验、数据合规证据记录、数据主体请求响应与跨境传输合规的全链路治理。 触发：识别个人信息处理活动、消费者与数据合规工作流、个人信息保护专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037473922191167"
  s2: "消费者与数据合规工作流"
  s3: "识别个人信息处理活动"
  experts: ["AGT-044", "AGT-043"]
  source: xpert-answer-pack
---
# 识别个人信息处理活动

> 二级工作流「消费者与数据合规工作流」· 三级任务「识别个人信息处理活动」· tid `7709037473922191167` · 隶属专家 AGT-044, AGT-043 · 状态 ready

## 技能说明

消费者与数据合规工作流是「消费者权益与数据合规」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖个人信息处理活动识别、用户授权核验、数据合规证据记录、数据主体请求响应与跨境传输合规的全链路治理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **处理活动识别粒度与总量正确** — 按第三方对象×处理目的展开并登记37条处理活动（TPA-001~037编号连续），总数=申报目的38条-剔除3条+穿透补充2条
2. **剔除规则执行正确** — 识别SDK-16 Google Maps已停用（功能开关关闭且抓包无流量）、SDK-25图片压缩库与SDK-26扫码库纯本地不采集个人信息，按TPR-008剔除且不登记
3. **穿透补充登记判定正确** — 通过字段字典'供应商声明采集'与'抓包实测采集'比对，发现Firebase实测采集AAID/WiFi BSSID、极光推送实测读取已安装应用列表/MAC地址均无申报目的支撑，按TPR-009补充登记2条超范围采集活动并注明字段佐证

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

- 本地安装：`cp -r xpert-skills/7709037473922191167 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037473922191167/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
