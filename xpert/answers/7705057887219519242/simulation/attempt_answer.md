【模拟作答-SWE-2代答，非真实豆包2.1Pro输出】

# 2025年11月推荐特征集合（商品推荐+复购召回场景）

**时间锚点**：T0=2025-10-31（含当日）｜ **数据**：附件01 SKU主数据26个、附件02订单行765行（448单）、附件03客户100名、附件04规则FT-001~012/BC-01~08
**交付物**：`attempt_deliverable.xlsx` 五表——特征字典(42特征)/用户特征明细(100×16)/商品特征明细(26×14)/配对特征明细(2,600×12)/口径与校验

## 一、特征体系（42个）

- **用户层 u_×16**：u_channel/u_site/u_tenure_days/u_has_member/u_order_cnt_all/u_order_cnt_90d/u_order_cnt_30d/u_amt_all/u_amt_90d/u_avg_amt/u_repurchase_flag/u_recency_days/u_diff_sku_cnt/u_top_cat1/u_channel_cnt/u_refund_cnt
- **商品层 i_×14**：i_name/i_cat1/i_cat2/i_price/i_price_band/i_weight/i_channel_cnt/i_sale_lines_all/i_qty_90d/i_gmv_90d/i_buyer_cnt_90d/i_order_cnt_90d/i_refund_qty/i_cold90
- **配对层 p_×12**：p_has_buy/p_buy_qty/p_buy_amt/p_buy_cnt/p_last_buy_days/p_refund_cnt/p_cat1_match/p_cat_qty/p_channel_avail/p_price_ratio/p_price_diff/p_new_cat_flag

## 二、核心口径执行

1. **有效订单**：仅"完成"计正向特征；6笔已退款订单（9行）只计 u_refund_cnt/i_refund_qty/p_refund_cnt。
2. **金额**：一律目录行金额USD（=零售价×数量，765行已验证一致），订单金额USD参考列未用（BC-08）。
3. **窗口**：30d=[10-02,10-31]、90d=[08-03,10-31]、全历史≤T0，边界含当日。
4. **TOP1类目平票**：件数降序+类目名升序（如CU-065出行=家居取"出行"）。
5. **缺失值**：未购→p_last_buy_days=-1；无购买→u_top_cat1="无"；u_avg_amt=0→p_price_ratio=-1；销售类无销量=0。

## 三、BC-01~08校验结果（全部通过）

| 案例 | 校验 |
|---|---|
| BC-01 退款购买 | 6对仅退款配对（CU-007×MB-300等）：p_has_buy=0、p_last_buy_days=-1、p_refund_cnt>0 ✓ |
| BC-02 XP-01新品 | i_*销售类全0、i_cold90=1、i_channel_cnt=0；100对配对p_channel_avail全0 ✓ |
| BC-03 90d零订单 | 恰25名客户u_order_cnt_90d=0 ✓ |
| BC-04 窗口首日 | CU-048之BO-0301(08-03)入90d、CU-060之BO-0391(10-02)入30d ✓ |
| BC-05 平票 | CU-065等并列类目按名升序取TOP1 ✓ |
| BC-06 新客 | CU-040注册10-27→u_tenure_days=5（含首尾）✓ |
| BC-07 单次购买 | 恰9名客户u_repurchase_flag=0 ✓ |
| BC-08 金额口径 | 全程用目录行金额，未用±3%浮动订单金额列 ✓ |

## 四、数据规模

- 用户特征：100客户×16特征全量产出（明细见xlsx"用户特征明细"）
- 商品特征：26 SKU×14特征（XP-01冷启动特征全0）
- 配对特征：100×26=2,600对×12特征（明细见xlsx"配对特征明细"，含未上架XP-01的100对）

## 五、口径假设披露

- p_refund_cnt=该客户对该SKU已退款行购买数量合计（"件数"按数量口径）；p_buy_*与p_last_buy_days按≤T0全历史累计；p_channel_avail=客户注册渠道∈SKU在售渠道（"|"分隔多值已拆分）；p_price_ratio=i_price÷u_avg_amt保留4位小数、p_price_diff保留2位；u_tenure_days按含首尾自然日计（注册日~T0）。
