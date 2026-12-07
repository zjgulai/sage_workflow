【模拟作答-SWE-2代答，非真实豆包2.1Pro输出】

# 《在售SKU属性治理缺口清单》
普查基准：ERP导出2025-10-31（27个在售SKU）× 渠道刊登快照2025-10-28（40条Active记录）｜规则：QM-01~QM-07 + A01~A16字典规范

## 一、缺口明细汇总（全量见Excel「缺口明细」表，共59项）

| 级别 | 缺口项数 | 涉及SKU | 分母 | 主要规则 |
|---|---|---|---|---|
| P0 | 24项 | 18个SKU（18/27=66.7%） | 27 SKU / 40条刊登 | QM-01平台必填10、QM-02跨系统7、QM-03类目错误1、QM-04在售类目必填6 |
| P1 | 29项 | 21个SKU（21/27=77.8%） | 同上 | QM-05枚举不规范28、QM-06数值异常1 |
| P2观察 | 6项 | 5个SKU（5/27=18.5%） | 同上 | A02主键格式4、包装尺寸疑似cm 2（无QM级别） |
| **合计** | **59项** | **27/27 SKU全覆盖** | | |

## 二、P0缺口明细（24项）

**QM-01 平台必填缺失（10项）**
- BB-1000：认证=无 → Amazon US缺CPC、Amazon EU缺CE（2项）
- BB-1100：认证=无 → Amazon US缺CPC
- BB-Rain：认证=无 → Amazon US缺CPC（配件类目矩阵不要求认证，但US平台必填仍触发）
- TP-02：认证=NMPA → Amazon US健康类缺FDA + 缺CPC（2项）
- FM-02：是否BPA-free=N → Amazon US喂养类需Y
- PT-03：是否BPA-free=N → Amazon US喂养类需Y
- BF-150：ERP认证=CPC缺CE → Amazon EU需CE（ERP侧）
- TK-Xmas：ERP认证=CPC缺CE → Amazon EU需CE（ERP侧）

**QM-02 跨系统不一致（7项，均以ERP为准回写渠道）**
- NB-DB01 单件重量 ERP900g vs Amazon US刊登750g（差16.7%>3%）
- NB-Pull 规格参数 ERP30片/包 vs Amazon US刊登36片/包
- BF-150 认证 ERP CPC vs Amazon EU刊登CPC+CE（须先ERP补CE）
- BS-4P 规格参数 ERP适合120x150cm床 vs Amazon US刊登适合140x200cm床
- CM-90 单件重量 ERP75000g vs Amazon US刊登7500g（差90%，ERP单位录入错误）
- SW-60 适用月龄 ERP1-3岁 vs Amazon US刊登12-36月（ERP先归一枚举）
- TK-Xmas 认证 ERP CPC vs Amazon EU刊登CPC+CE（须先ERP补CE）

**QM-03 类目归属错误（1项）**
- MB-300 二级类目=安全座椅 → 应为「提篮」（商品为新生儿提篮，历史异常2025-10-20确认）

**QM-04 类目必填缺失·在售渠道关联（6项）**
- BS-300：产地、包装尺寸缺失（洗护类目必填，在售Amazon US）
- CM-50：规格参数缺失（护肤类目必填，在售Amazon EU）
- TK-100：是否含小零件缺失（玩具类目必填，在售Amazon US+TikTok US）
- PT-03：适用月龄缺失（喂养类目必填，在售Amazon US）
- CM-Winter：颜色款式缺失（服饰类目必填，ERP表无此字段，在售TikTok US）

## 三、P1缺口（29项，可程序化修复为主）

- **QM-05 枚举值不规范28项**：认证多值分隔符「+」未归一为「;」共21个SKU（CS-200/MB-300/NB-DB01/NB-DB02/NB-Pull/FW-80/BF-250/FM-02/SC-250/BS-4P/CM-90/MP-60/BS-300/CM-50/TK-100/SW-60/HT-01/NP-01/PT-03/SW-01/CM-Winter）；材质非枚举3项（CS-200/MB-300=PP+ABS复合材质、HT-01=棉涤混纺）；适用月龄非枚举3项（CS-200=0-4岁、SW-60=1-3岁、SW-01=0-6个月）；产地别名1项（CM-Winter=China→中国）。
- **QM-06 数值异常1项**：CM-90单件重量75000g超出床垫类5-2500g区间，须回供应商确认（历史记录实物7.5kg，刊登7500g正确，ERP单位录入错误）。

## 四、P2观察项（6项，无QM级别）

- A02 SKU编码格式4项：NB-Pull/BB-Rain/CM-Winter/TK-Xmas含小写字母，不符^[A-Z]{2}-[A-Z0-9]{2,6}$——主键跨系统引用面广，建议确认放宽规则而非改码。
- 包装尺寸疑似cm未转mm 2项：HT-01=35x15x90、CM-Winter=35x30x15（量级为cm，应×10转mm）。

## 五、整改优先级（QM-07：P0>P1>P2→渠道曝光Amazon US>EU>TikTok>ML>Shopify→库龄）

库龄风险数据附件未提供，第三排序键不可用，按级别+渠道曝光执行。Top优先项：
1. TP-02 Amazon US缺FDA+CPC（健康类合规，US曝光最高）
2. BB-1000/BB-1100/BB-Rain Amazon US缺CPC（3个SKU同类缺陷可批量整改）
3. FM-02/PT-03 Amazon US喂养类BPA-free=N
4. NB-DB01/NB-Pull/BS-4P/CM-90/SW-60 Amazon US刊登回写（5项QM-02）
5. MB-300类目修正（ERP内部，影响US安全座椅类目归属）
6. BS-300/CM-50/TK-100/PT-03/CM-Winter类目必填补录
7. Amazon EU侧：BB-1000缺CE、BF-150/TK-Xmas缺CE+刊登回写
8. P1批量枚举归一（程序化修复，21个SKU认证分隔符一键处理）

## 六、零缺口SKU清单

**0个**——27个在售SKU全部存在至少1项P0/P1缺口，无零缺口SKU（分母27）。

## 七、跨系统不一致回写方向（QM-02，7项）

统一原则：QM-02以ERP为准回写渠道；但当ERP自身缺平台必填（BF-150/TK-Xmas缺CE、CM-90单位错误、SW-60枚举未归一）时，先修ERP再回写，避免把错误同步到渠道。详见Excel「跨系统不一致回写建议」表。
