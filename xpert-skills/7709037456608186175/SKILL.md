---
name: xpert-7709037456608186175
description: " 触发：发布转化优化方案、转化率优化工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037456608186175"
  s2: "转化率优化工作流"
  s3: "发布转化优化方案"
  experts: ["AGT-023", "AGT-035"]
  source: xpert-answer-pack
---
# 发布转化优化方案

> 二级工作流「转化率优化工作流」· 三级任务「发布转化优化方案」· tid `7709037456608186175` · 隶属专家 AGT-023, AGT-035 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **版本树与发布边界正确** — 明确发布对象=棉朵BloomBaby独立站首页，版本链H1.8现行稳定版（2025-10-14上线/回滚基线）→H2.0楼层重排候选版（2025-11-14冻结/本次发布）→H2.1个性化推荐权重预留版（不进本次发布）；灰度窗口2025-1…
2. **楼层重排矩阵完整准确** — 8楼层齐备且位次正确：F01首屏焦点Banner 1→1、F02育儿内容种草2→6、F03品类导航宫格3→2、F04奶粉纸尿裤补货专区4→3、F05会员权益与券入口5→4、F06个性化推荐6→5、F07新品与品牌馆7→7、F08服务保障8→…
3. **流量基线与分流一致性正确** — 日均UV=48,000，排除率7.5%→eligible UV=44,400/日；PV/UV=2.4→eligible PV=106,560/日；设备结构手机H5 54%/小程序21%/PC 19%/Pad 6%，移动端81%；登录用户us…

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

- 本地安装：`cp -r xpert-skills/7709037456608186175 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037456608186175/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
