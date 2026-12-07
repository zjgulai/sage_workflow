【模拟作答-SWE-2代答，非真实豆包2.1Pro输出】

# 商品搜索词分析与否定收割建议表 · 作答摘要（双11第一周 2025-11-08~11-14，93条搜索词）

## 一、五类分类计数（ST-001~007，互斥完备）

| 分类 | 计数 | 规则 |
|---|---|---|
| 收割 | **38** | ST-005：订单≥5 且 ACOS≤品类基准×0.6 且 CVR≥基准×0.8 |
| 高效 | **11** | ST-006：订单≥2 且 ACOS≤基准×1.2 且 CVR≥基准×0.5 |
| 否定 | **23** | ST-002a/b + ST-004粒度 |
| 观察 | **20** | 未达收割/否定/高效阈值 |
| 品牌词-保护 | **1** | ST-003（bloom baby sale 触发ST-002a但含品牌名→保护） |
| 合计 | 93 | — |

## 二、否定建议清单（23条）与节省测算

- **粒度分布：Exact 20条 / Phrase 3条**。Exact=完全不相关（品类/人群/用途/配件/二手错配）；Phrase=主题偏离但词根可能误伤（cloth diapers、baby lotion、kids scooter）。
- 规则命中：ST-002a（点击≥30且订单=0）20条；ST-002b（点击≥50且订单≤1且ACOS>基准×2）3条——cloth diapers(ACOS95%>50%)、baby lotion(227.3%>44%)、kids scooter(80%>60%)，均按ST-004判Phrase。
- 典型否定：adult diapers(85击/0单/$22.4)、dog diapers、diaper cake、free diapers samples、japanese diapers、diaper genie、stroller for dogs、used baby stroller、stroller wheels replacement、stroller fan clip、baby bottle dryer、bottle brush、crib rail、bed canopy baby、nursery organizer、pet shampoo、adult body wash、baby swing、ride on car kids、kids tablet、kids scooter、cloth diapers、baby lotion。
- **节省测算（上限口径）= Σ否定词花费 = 623.70 USD**。
- **冲突检查**：①否定词不覆盖收割词词根——PASS（20条Exact仅覆盖自身，3条Phrase(cloth diapers/baby lotion/kids scooter)不含收割词根）；②与既有否定词库不重复——PASS（提示adult diapers与既有diapers for adults为同义词序变体，建议执行时归并确认）；③品牌词保护——PASS。

## 三、收割建议清单（38条，加Exact精准词）

头部收割词：nb diapers size 1(52单/CVR12.7%/ACOS6.6%)、bloombaby diapers(38单/3.9%)、anti colic baby bottle(41单/5.3%)、baby wash and shampoo(36单/11.1%)、lightweight baby stroller(34单/2.9%)、baby sensory toys(30单/8.8%)等。
**品牌防御性收割6条**：bloombaby diapers / bloombaby stroller / bloombaby bottle / bloombaby bedding / bloombaby wash / bloombaby toys——均标注防御性收割，加Exact并从Broad/Phrase隔离防蚕食。
收割38条合计：订单855、销售额42,208 USD、花费2,347.20 USD（第一周）。

## 四、观察词说明（19条）

- **数据不足**：diapers newborn(点击20<30)；
- **低效(CVR边界)**：jogging stroller——CVR按ST-001复算=4/135=2.96%<基准6%×0.5=3.0%（报告列示3.0%为四舍五入），判观察；
- **低效(CVR<基准×0.5或ACOS>基准×1.2)**：cheapest diapers(CVR5.8%<9.6%)、car seat and stroller combo、baby bibs、high chair、baby spoon set、formula dispenser、crib mattress twin、baby bed guard、baby powder/baby oil/hand sanitizer baby/baby soap bar(ACOS 29.5%~57.6%超线)、baby teether toys(CVR3.9%临界)、baby doll/stuffed animals baby(ACOS~40%、CVR1.6%)；
- **意图偏离**：stroller organizer bag、baby registry diapers、baby soap bar等非主推品类/礼品/周边意图。
处理：保留下期复评，不进否定/收割。

## 五、口径说明

- ACOS=花费÷销售额；CVR=订单÷点击；CTR=点击÷曝光（搜索词粒度）；
- 品类基准=2025-08-01~10-31各SP活动同品类SP中位（纸尿裤12%/25%、大件出行6%/32%、喂养9%/28%、家居床品7%/30%、洗护10%/22%、玩具8%/30%）；
- 品牌词清单：bloombaby/bloom baby/棉朵变体；
- 归并口径：同词根变体合并，本期否定23条无可归并对。

## 六、交付物

《商品搜索词分析与否定收割建议表》xlsx 6表：分类总览/逐词判定(93行)/否定建议清单(23行+节省)/收割建议清单(38行)/观察词说明(19行)/口径与冲突检查。全部分类可由附件02明细按ST-001~007独立复算。
