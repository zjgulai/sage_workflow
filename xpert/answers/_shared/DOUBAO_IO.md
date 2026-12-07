---
title: 豆包实测输入输出契约
doc_type: workflow
module: xpert
topic: doubao-real-test-io
status: stable
created: 2026-11-29
updated: 2026-11-29
owner: self
source: human+ai
---

# 豆包实测输入输出契约

每题一次独立豆包实验。输入三件套固定，输出四件套回填表单。

## 输入（喂给豆包的）

| 输入 | 来源 | 说明 |
|---|---|---|
| 实验提示词 | `tmp/doubao_run_pack/prompts/PROMPT_<tid>_<s3>_实验提示词.txt` | 由 `answer.json`「提示词」行生成；只粘 `====` 后正文 |
| 附件 ×5 | `answers/<tid>/attachments/` | xlsx，全部上传；不得增删改 |
| 模型设置 | 豆包工作.app | 豆包 2.1 Pro + 推理强度「高」，每题新会话 |

禁止喂给豆包：`deliverables/`（GT 交付物）、`answer.json` 评分标准、`simulation/` 模拟产物、「理想回复附件」。

## 输出（豆包产出的 → 落盘/回填）

| 输出 | 落盘位置 | 表单字段（answer.json 行） |
|---|---|---|
| 输出文本全文 | `answers/<tid>/doubao_output/doubao_out_text.txt` | 「豆包工作任务模式（2.1 Pro）输出文本」textarea |
| 交付物文件 | `answers/<tid>/doubao_output/<文件名>.xlsx` | 「输出附件」file |
| 分享链接 | — | 「回答分享链接」textarea（`doubao.com/thread/...` 或飞书表格链接） |
| 反馈链接 | — | 「回答反馈链接」textarea（必填性因题而异） |
| 模型版本确认 | — | checkbox：界面确认为豆包 2.1 Pro 高时勾选 |
| 难度 / 评级 / 评价 / 运行时长 | — | 按 GT 实质差异评定（见 SUBMISSION_SOP §3） |

## 状态口径

- `doubao_output/` 有文件 = 已实测；清单见 `tmp/doubao_run_pack/豆包实测总清单.csv`
- 实测后用真实输出**替换** answer.json 豆包区占位值；模拟记录留 `simulation/` 备查不删
- 提交权威验证：「已完成全部题目」页面 + 工作台计数，不凭 toast
