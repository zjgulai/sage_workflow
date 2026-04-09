# Phase 3 异常矩阵

| Graph | Case ID | 异常类型 | 触发条件 | 预期恢复策略 | Result | Severity |
|---|---|---|---|---|---|---|
| CBEC_CROSS_BORDER | CBEC-EX-01 | 上游缺失 | 跳过 `da-amazon-sorftime-research` 直接进入 `pp-product-research-matrix` | 回退到默认类目信号 + 标记置信度下降 | PASS | P2 |
| CBEC_CROSS_BORDER | CBEC-EX-02 | 输入冲突 | `price` 低价策略 vs `premium positioning` | 触发策略裁决分支，输出双方案与决策门槛 | PASS | P2 |
| CBEC_CROSS_BORDER | CBEC-EX-03 | 并行结果不一致 | VOC 与 Social 对同主题情感相反 | 进入冲突合并器，按样本量加权 | PASS | P2 |
| CBEC_SKILLS | CS-EX-01 | 上游缺失 | `mis-market-insight-synthesizer` 缺少趋势输入 | 使用历史周报兜底并标记 stale data | PASS | P2 |
| CBEC_SKILLS | CS-EX-02 | 路由歧义 | 同一 prompt 同时命中 `JSA` 和 `TTA` | 按“先研究后策略”优先级路由 | PASS | P2 |
| CBEC_SKILLS | CS-EX-03 | 输入冲突 | 用户画像与渠道反馈矛盾 | 输出冲突解释与补采样动作 | PASS | P2 |
| ECOMMERCE_OPERATION | EO-EX-01 | 上游缺失 | 缺少 `ecom-csv-processor` 汇总结果 | 改走快速快照链路 `EQS` 并降级结论 | PASS | P2 |
| ECOMMERCE_OPERATION | EO-EX-02 | 并行结果不一致 | SEO 建议与 CRO 建议关键词方向冲突 | 保留可验证实验优先并挂起冲突项 | PASS | P2 |
| ECOMMERCE_OPERATION | EO-EX-03 | 路由歧义 | 上新任务同时命中营销与供应链入口 | 按库存约束优先供应链，再进入营销编排 | PASS | P2 |
| KNOWLEDGE_ENGINEERING | KE-EX-01 | 上游缺失 | `density` 未返回评分 | 使用 extractor 直接提取并标注 low-confidence | PASS | P2 |
| KNOWLEDGE_ENGINEERING | KE-EX-02 | 输入冲突 | taxonomy 标签冲突（同义词/反义词混入） | normalizer 触发词表回写并重分桶 | PASS | P2 |
| KNOWLEDGE_ENGINEERING | KE-EX-03 | 并行结果不一致 | bucketer 与 similarity 重复判定不一致 | 以 similarity 阈值优先，bucketer 结果回溯 | PASS | P2 |