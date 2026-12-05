---
name: xpert-7709037458020765481
description: " 触发：识别目标市场监管要求、目标市场进入工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037458020765481"
  s2: "目标市场进入工作流"
  s3: "识别目标市场监管要求"
  experts: ["AGT-024"]
  source: xpert-answer-pack
---
# 识别目标市场监管要求

> 二级工作流「目标市场进入工作流」· 三级任务「识别目标市场监管要求」· tid `7709037458020765481` · 隶属专家 AGT-024 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件02 SG-01~08与附件03 TH-01~08为准：全集=附件01拟进入SKU-01~SKU-20共20项，逐SKU按双市场监管类目键分别判定；处理顺序=宣称风险扫描→双市场归属判定→动作分级→费用时限套算→差异抽取→矩阵生成；边…
2. **宣称风险判定正确** — 附件04逐项映射：3项SKU命中宣称标记——SKU-09←R-01疗效宣称、SKU-14←R-04母乳替代宣称双市场均须前置宣称整改（20个工作日，删除宣称后按原路径准入，不转药品通道）；SKU-08←R-02防晒宣称仅附加SPF测试报告（…
3. **新加坡端判定正确** — 产品级准入动作7项=化妆品通知6项（SKU-05~10，HSA按ACD上市前通知）+器械Class B注册1项（SKU-18）；产品级免办13项=一般消费品4+食品4（归SFA企业级进口许可、产品免注册）+营养补充剂2（无上市前审批、经销商…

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

- 本地安装：`cp -r xpert-skills/7709037458020765481 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037458020765481/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
