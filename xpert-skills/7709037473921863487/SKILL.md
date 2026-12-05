---
name: xpert-7709037473921863487
description: "商品与内容治理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖平台商品与内容违规从线索核验、证据确认、处置决策到审批提交与留痕的全链路质量门禁。 触发：核验内容违规证据、商品与内容治理工作流、内容审核专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037473921863487"
  s2: "商品与内容治理工作流"
  s3: "核验内容违规证据"
  experts: ["AGT-045", "AGT-022"]
  source: xpert-answer-pack
---
# 核验内容违规证据

> 二级工作流「商品与内容治理工作流」· 三级任务「核验内容违规证据」· tid `7709037473921863487` · 隶属专家 AGT-045, AGT-022 · 状态 ready

## 技能说明

商品与内容治理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖平台商品与内容违规从线索核验、证据确认、处置决策到审批提交与留痕的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件01/03为准：20条线索×40件证据全量核验，核验基准日2025-12-02，快照版本SNAP-20251130；结论三级属实/存疑/不实；证据分级A/B/C/D与状态（有效/存疑/无效）为两个维度
2. **原图EXIF判定正确** — E-1101-01/E-1105-01原图EXIF完整且拍摄时间早于提交→A/有效；E-1102-01拍摄时间2025-11-25晚于提交2025-11-22且含Photoshop Express编辑标记→D/无效
3. **截图篡改检测判定正确** — E-1107-01/E-1119-01合成对比图检出拼接痕迹（分辨率不一致+拼接边缘）→D/无效；E-1111-02巡检抓取图分辨率不足无法检测→C/存疑；其余截图篡改未检出→C/有效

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

- 本地安装：`cp -r xpert-skills/7709037473921863487 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037473921863487/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
