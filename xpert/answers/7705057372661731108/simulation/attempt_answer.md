【模拟作答-SWE-2代答，非真实豆包2.1Pro输出】

# Amazon US刊登内容合规审查与修正表（模拟作答）

## 一、审查结论总览

对15个SKU按标题/五点描述/商品描述/关键属性/图片/变体六个维度全量审查，共识别**57条缺陷**（详见交付物《缺陷明细》sheet逐条列出字段/规则编号/问题/命中词条/修正建议）。

- **可直接发布：0个**
- **修正后发布：2个**——NB-DB01（仅bullet5促销词+图片少1张）、BS-4P（仅属性缺项，填充物/可调节性适用性待确认）
- **阻断·须补证：13个**——FW-80、BF-150、SC-250、FM-02、CM-90、MP-60、BS-300、CM-50、TK-100、SW-60、BB-1000、CS-200、TP-02

## 二、各SKU缺陷摘要

| SKU | 缺陷数 | 主要问题 | 发布建议 |
|---|---|---|---|
| NB-DB01 | 2 | bullet5"Best value...guaranteed"；图片5张<6 | 修正后发布 |
| FW-80 | 6 | 标题202字符+★+Hypoallergenic；bullet"99.9% pure water"与浸渍液矛盾、"Kills germs"未证实功效；缺净含量/食品接触级 | 阻断·须补证 |
| BF-150 | 2 | bullet5"FDA approved"与认证待补矛盾；缺变体维度 | 阻断·须补证 |
| SC-250 | 4 | bullet1"100%...guaranteed forever"；主图场景图非白底；仅4张图；缺认证/变体维度 | 阻断·须补证 |
| FM-02 | 3 | 标题全大写；bullet4"Certified organic"未证实；缺3项属性 | 阻断·须补证 |
| BS-4P | 1 | 缺填充物/可调节性（四件套无被芯，适用性待确认） | 修正后发布 |
| CM-90 | 6 | 标题202字符+Orthopedic+Safe Sleep；bullet1骨科/脊柱发育宣称、bullet2 Doctor recommended；缺可调节性 | 阻断·须补证 |
| MP-60 | 4 | bullet1"100% waterproof"；bullet5"Cure/therapeutic"医疗宣称；缺3项属性；图5张 | 阻断·须补证 |
| BS-300 | 3 | 标题+bullet1 Organic/Organic certified无认证；缺INCI | 阻断·须补证 |
| CM-50 | 5 | 标题+b3"Pediatrician Recommended FDA Approved"；b1"treats/cures"；b4 hypoallergenic/safe需CPSIA；缺INCI | 阻断·须补证 |
| TK-100 | 7 | 标题/bullet3年龄口径冲突（Ages 1 2 3 4、0-36月 vs 属性12月+）；b5 safest/guaranteed/non-toxic；认证待补；主图场景图+仅4张 | 阻断·须补证 |
| SW-60 | 3 | 标题+bullet2 Physical therapy/occupational therapy康复宣称；缺认证/电池/变体维度 | 阻断·须补证 |
| BB-1000 | 3 | 标题205字符；bullet4"Airplane travel approved"；认证待补+缺折叠尺寸/变体维度 | 阻断·须补证 |
| CS-200 | 4 | 标题"FMVSS 213 Certified"与属性待补矛盾；bullet1 safest、b2 certified；缺承重/尺寸/适用月龄/变体维度 | 阻断·须补证 |
| TP-02 | 4 | 标题"Medical Grade"；bullet2 clinical/Medical grade/doctors、bullet3 Diagnose；FDA 510(k)待补 | 阻断·须补证 |

## 三、修正后标题要点（全部≤200字符、无禁用词、品牌仅1次）

- **需重写标题（8个）**：FW-80→"BloomBaby Baby Wipes 80ct Unscented Thick Soft Cleaning Wipes for Newborns and Toddlers, 6 Packs"；FM-02→"BloomBaby Baby Food Maker 400W Steam Blend Puree Machine for Homemade Baby Food"；CM-90→"BloomBaby Baby Crib Mattress 90x190cm Memory Foam Breathable Waterproof Cover Medium Firm for Newborns Infants Toddlers"；BS-300→"BloomBaby Baby Shampoo and Body Wash 2 in 1 Gentle Tear Free Daily Clean 300ml for Newborn Sensitive Skin"；CM-50→"BloomBaby Diaper Rash Cream 50g Zinc Oxide Soothing Ointment for Babies"；TK-100→"BloomBaby Building Blocks Set 100pcs Educational STEM Toys for Kids Ages 1 and Up"；SW-60→"BloomBaby Sensory Ball 60cm Inflatable Exercise Ball for Babies Toddlers Balance Coordination Play"；TP-02→"BloomBaby Forehead Thermometer Infrared Digital Thermometer Fever Detector for Baby Adults 32-42C"
- **超长标题精简（2个）**：BB-1000→"BloomBaby Lightweight Stroller BB-1000 Full Recline One Hand Fold Travel System Compact Baby Carriage with Canopy Storage Basket for Newborns up to 15kg"（152字符）；CS-200→"BloomBaby Convertible Car Seat 9-36kg Group 0 1 2 3 FMVSS 213 Side Impact Protection for Infants Toddlers"（105字符，删Certified）
- **原标题合规（5个）**：NB-DB01、BF-150、SC-250、BS-4P、MP-60（BPA Free/Tear free属材质事实豁免）

## 四、缺陷统计

- 按维度：标题14条、五点描述23条、商品描述0条、关键属性14条、图片6条、变体0条，合计57条。
- 高频规则：LT-23属性缺失/值错误16条（几乎全部SKU）；LT-12未证实认证/功效宣称12条；LT-06医疗功效宣称9条；LT-05/LT-11促销与绝对化宣称10条；LT-25安全宣称无支撑4条；LT-21图片<6张4条；LT-01超长3条；LT-20主图非白底2条；LT-02全大写1条；LT-03特殊符号1条。
- LT-14（描述≤2000字符）、LT-10（bullet≤500字符）、LT-22（图片文字）、LT-24（变体一致性）、LT-08（标题要素）经核对未见违规。

## 五、关键判断说明

1. **阻断口径**：按附件02口径说明，含医疗宣称（LT-06）、未证实认证（LT-12）、图片严重缺失（LT-20+LT-21叠加）即阻断。13个SKU命中其一。
2. **属性判定**：一级类目映射至附件04属性表（尿裤湿巾→消耗品、喂养器具→喂养、睡眠家居→家居、洗护护肤→洗护、健康监测→健康）。"待补"状态的认证属性按未完成处理；TK-100的bullet年龄（0-36月）与属性（12月+）冲突系口径说明点名示例，按LT-23计。
3. **豁免处理**：BPA Free、Tear free、lump free、gap free属材质/结构事实描述，按WL说明不计free违规；"99.9% pure water"虽非100%，但与规格主数据浸渍液矛盾，按LT-12计。
4. **待确认项**：BS-4P/CM-90/MP-60的填充物、可调节性、床品件数等家居类属性对床品/床笠的适用性需类目运营确认；图片LT-22（图片内文字）与占比/像素指标无导出数据，按备注未见异常处理。
