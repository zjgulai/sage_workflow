---
name: voc-labeling-api-sop
description: VOC 自动打标 REST API 完整 SOP skill。当用户需要：调用公网打标 API、开发新功能/endpoint、升级发布、排查 worker/provider 问题、对比串行 vs 并发两个版本、或理解打标链路架构时使用。包含
  8 阶段开发-测试-发布闭环、完整字段清单、状态机、错误码、worker pipeline 分析、安全边界和持续监控规程。触发词：voc labeling api sop。
triggers:
- 打标 API
- voc-labeling-service
- review-label-jobs
- 串行 API
- 并发 API
- worker 打标
- DeepSeek adapter
- quality gate
- api.lute-tlz-dddd.top
- 发布打标服务
- 打标工作流 API
version: 1.0.0
complexity: standard
compatibility:
  claude:
    status: native
  kimi:
    status: native
  cursor:
    status: native
  gpt:
    status: bridge
  minimax:
    status: bridge
when_not_to_use:
- 超出本技能声明职责边界的无关通用闲聊或缺少必要输入上下文的请求
---

# VOC 自动打标 REST API SOP Skill

## 核心文档定位

| 文档 | 路径 | 用途 |
|---|---|---|
| **API 分析**（字段/状态机/架构）| `docs/superpowers/plans/2026-07-13-voc-labeling-rest-api/API-ANALYSIS-2026-08-09.md` | 调用集成、字段查阅 |
| **开发-测试-发布 SOP**（8阶段）| `docs/superpowers/plans/2026-07-13-voc-labeling-rest-api/VOC-API-DEV-TEST-DEPLOY-SOP.md` | 新功能开发、发布流程 |
| **调用手册**（curl 示例）| `docs/superpowers/plans/2026-07-13-voc-labeling-rest-api/09-api-calling-guide.md` | 快速调用验证 |
| **并发方案**（架构决策）| `docs/superpowers/plans/2026-07-13-voc-labeling-rest-api/11-concurrent-api-solution-and-runbook.md` | 并发扩容、容量规划 |

## 快速答题路由

| 问题 | 去哪里 |
|---|---|
| 怎么调用打标 API？ | API 分析 §二 + 调用手册 §6-10 |
| job 状态是什么意思？ | API 分析 §三（状态机）|
| 报错 SUBMISSION_BUSY 怎么处理？ | API 分析 §四（错误码）→ 复用 Idempotency-Key 退避重试 |
| 串行 vs 并发有什么区别？ | API 分析 §一 |
| worker 打标流程是什么？ | API 分析 §五（Worker Pipeline）|
| 怎么发布新版本？ | SOP Phase 5-7 |
| 如何加新 endpoint？ | SOP Phase 1-4 |
| 生产告警怎么处理？ | SOP Phase 8 + 监控告警表 |

## 两个 API 版本速查

```
串行版（旧）: 1 worker, max_active_jobs=1
并发版（线上）: 4 workers, max_active_jobs=8, 真实并行4个
公网地址: https://api.lute-tlz-dddd.top
主入口: POST /v1/review-label-jobs
```

## 自动接受标签的 4 个条件

```
1. job.status = "completed"
2. results[0].status = "completed"  
3. results[0].needs_manual_review = false
4. quality.quality_gate_status = "passed"
```

## Worker Pipeline 核心流程

```
review_content
  → serialize JSONL (client_row_id=review-1)
  → select_candidates() 关键词匹配 + 负向词过滤
     → 无候选 → NEEDS_REVIEW(no_candidates)（不调 provider）
  → DeepSeekSandboxAdapter.label()
     → thinking=disabled, temperature=0, max_tokens=650
     → FIXED_SYSTEM_CONTRACT（防 prompt injection）
  → normalize_provider_payload()（tag_id合法+confidence≥floor+evidence存在）
  → checkpoint.save()（行级断点续跑）
  → QualityReport → terminal state
```

## 发布 SOP 8 阶段概要

```
Phase 1: 需求&决策 → 记录 00-decision-record.md
Phase 2: 合约定义 → contract-first，先改 contracts/ 再写实现
Phase 3: 本地实现 → 遵守安全边界，不存 plaintext secret
Phase 4: 测试套件 → 573/573 全通过，静态检查全通过
Phase 5: 构建冻结 → hash-locked image，记录 SHA-256
Phase 6: Staging E2E → 健康检查+单条+4路并发 canary
Phase 7: 发布canary → 8步顺序发布，保存 receipt
Phase 8: 持续监控 → systemd timer 每60s采集，20项指标
```

## 关键配置文件

```
deploy/voc-labeling-service/
├── compose.tencent-evaluation.yaml      ← worker replicas=4
├── config/runtime-config.*.json        ← max_active_jobs=8, submission_mode
├── continuous-monitor.*.json            ← 20项监控阈值
├── nginx-vhost.tencent-evaluation.conf  ← 443 TLS反代到18521端口
└── Dockerfile                           ← 固定 base digest, UID 10001
```

## 常用运维命令

```bash
# 服务状态
docker compose -f deploy/voc-labeling-service/compose.tencent-evaluation.yaml ps

# 查看 worker 日志
docker compose ... logs --tail=50 worker

# 检查 DB job 状态分布
docker exec voc_labeling_api_postgres psql -U postgres -d voc_labeling \
  -c "SELECT status, COUNT(*) FROM label_jobs GROUP BY status;"

# 手动触发监控
systemctl start voc-labeling-continuous-monitor.service
```

## 输入

- 业务目标描述与相关结构化数据上下文。


## 输出

- 结构化分析结果、边界说明与可执行行动建议。
