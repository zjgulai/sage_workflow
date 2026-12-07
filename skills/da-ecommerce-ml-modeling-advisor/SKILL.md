---
name: da-ecommerce-ml-modeling-advisor
description: |
  Use when the user needs to turn an e-commerce prediction, segmentation, recommendation, coupon targeting, churn, LTV, risk, VOC clustering, or repurchase problem into an ML modeling plan.
  中文触发：机器学习建模方案、预测模型设计、特征工程、模型验证方案、
  复购预测、流失预警、优惠券精准投放、LTV、用户分群、VOC 聚类、
  排序/推荐/异常检测建模。不适用：常规销售报表、库存补货、产品市场备忘录、
  实际训练/部署模型。
version: "0.1.0"
complexity: "complex"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    input:
      type: string
      minLength: 1
    output:
      type: string
      minLength: 1
    model:
      type: string
      minLength: 1
    api_key:
      type: string
      minLength: 1
    format:
      type: string
      minLength: 1
  required:
  - input
output_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  description: Typed object envelope returned by the canonical core.py/run.py entrypoint; field-level refinements may narrow this baseline.
  properties:
    result: {}
    report_text:
      type: string
    output_file:
      type: string
runtime:
  allowed_tools:
  - filesystem.read
  - filesystem.write
  - llm.openai-compatible
  risk_level: medium
  side_effects:
  - external_provider_request
  - local_file_write
  approval_required: true
  network_access: restricted
---

# E-Commerce ML Modeling Advisor

## 单一职责

本 Skill 只负责把电商业务问题转化为可执行的 ML 建模方案：标签、样本窗口、特征、模型族、验证指标、解释性、监控和业务动作映射。

它不负责直接训练模型、部署线上服务、写生产代码、替代 BI 复盘、替代库存补货计算，或替代选品研究。

## 使用边界

适用于：

- 30 天复购预测、流失预警、优惠券响应、LTV/高价值用户识别。
- 商品推荐、交叉销售、风险/售后预测等 tabular prediction 任务。
- 用户分群、VOC 聚类稳定性、评论主题到人群策略的建模方案。
- 需要选择 Logistic Regression、Random Forest、GBDT、LightGBM、XGBoost、CatBoost、Stacking 等模型族的业务建模任务。
- 需要设计 PR-AUC、Precision@TopK、Recall@TopK、Lift、ROI、SHAP 和 drift monitoring 的任务。

不适用于：

- 历史订单 CSV 的 GMV、AOV、转化率复盘，使用 `da-ecom-insights`。
- 库存预测、补货量、安全库存、断货风险计算，使用 `scm-inventory-forecaster`。
- SKU 级选品采集、市场机会矩阵、竞品页面分析，使用 `cross-border-product-selection` 或 `pp-product-research-matrix`。
- 评论情绪、痛点、主题聚合本身，使用 `da-voc-sentiment-analyzer`。
- 生产级模型训练、MLOps、实时服务部署，由工程实现流程承接。

## 工作流

1. 澄清业务决策：谁会使用模型输出，模型分数会触发什么动作。
2. 定义建模任务：分类、回归、排序、聚类或异常/风险识别。
3. 定义标签和时间窗口：预测点、观察窗、表现窗、正负样本和排除规则。
4. 盘点数据源：用户、订单、商品、行为、营销、售后、物流、VOC。
5. 设计特征：RFM、品类偏好、生命周期、行为强度、营销触达、服务体验、时序变化。
6. 选择模型族：先建 baseline，再选择 GBDT/Random Forest/CatBoost/Stacking 等候选。
7. 设计验证：时间切分优先，输出离线指标、TopK 业务指标和 ROI 口径。
8. 设计解释：feature importance、SHAP、分群解释和可行动原因。
9. 设计监控：数据漂移、分数分布、TopK 命中率、业务 KPI、分群表现。
10. 映射业务动作：按分数层级、用户群、商品/品类输出可执行策略。

## 模型选择规则

- 复购、流失、优惠券响应、售后风险：Logistic Regression baseline + LightGBM/XGBoost/CatBoost 主模型。
- LTV、订单金额、购买频次：GBDT regression baseline 后再比较业务误差和 ROI。
- 推荐/交叉销售：候选召回 + 排序评分，关注 NDCG、MAP、Hit Rate 和业务转化。
- 用户分群/VOC 聚类：先用聚类和 bagging/averaging 稳定性评估，不把 GBDT 当无监督聚类主模型。
- Stacking 只能在 baseline 和单模型已验证不足时使用，不能作为默认复杂化方案。

## 强制输出

每次输出必须覆盖：

- Business Decision
- Modeling Task Definition
- Label And Time Window
- Data Source And Feature Plan
- Model Candidate Plan
- Validation Plan
- Explainability Plan
- Deployment/Scoring Plan
- Monitoring Plan
- Business Action Mapping
- Risks And Non-goals

## 质量门槛

- 未定义标签和时间窗口前，不允许推荐具体模型。
- 时间敏感行为预测默认使用时间切分；使用随机切分必须解释原因。
- 不能只报告 AUC；必须补充 PR-AUC、TopK、Lift、Recall@TopK 或业务 ROI。
- 不能输出黑盒分数；必须说明分数如何触发业务动作。
- 不能把样例代码、虚拟数据或概念架构包装成已上线生产方案。

## 配套文件

- `references/model-selection-rules.md`
- `references/output-template.md`
- `references/duplicate-map.md`
- `examples/repurchase-prediction-plan-example.md`
- `tests/red-cases.md`
