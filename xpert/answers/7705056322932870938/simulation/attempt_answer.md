【模拟作答-SWE-2代答，非真实豆包2.1Pro输出】

# 《三市场核心信息翻译质检报告》作答（黑五发布前全量质检）

## 一、质检范围与方法

- 质检对象：附件02全部 **36 个质检单元**（12 SKU × 3 市场：Amazon US / TikTok Shop UK / Mercado Libre MX）× 4 字段（标题/卖点/描述/规格行）= **144 个译文字段**。
- 依据：附件01 中文源文案（数值/术语比对源）、附件03 术语表+市场规范（长度上限/单位换算/禁用宣称与认证口径）、附件04 规则 TQ-001~009 及 SOP。
- 执行方式：对 144 个字段逐格核验——CJK字符/【】占位符/TODO扫描（TQ-001）、禁用宣称词表比对（TQ-005）、标题字符计数（TQ-006）、术语表逐词核对（TQ-002）、拼写与语域检查（TQ-007/TQ-008）、spec字段单位形态与源数值比对（TQ-003/TQ-004），按 TQ-009 分级。

## 二、缺陷分级统计（TQ-009）

字段级缺陷记录 **34 条**（分母=144 个译文字段；一字段可命中多条规则，按字段×规则逐条记录）：

| 规则 | 级别 | 条数 | 主要命中 |
|---|---|---|---|
| TQ-001 源语言残留 | P0 | 3 | NB-DB02 MX描述【进口原装】占位符、TK-210 MX卖点整句中文、SW-60 US描述「竹纤维」 |
| TQ-005 违规宣称 | P0 | 4 | NB-DB02 US「FDA approved」、SH-320 US「Certified organic」、CS-200 US「Doctor recommended」、CM-90 MX「100% hipoalergénico garantizado」 |
| TQ-002 术语违规 | P1 | 4 | NB-DB02 UK标题diapers应nappies、CM-90 UK卖点误植西语pañales、BB-1000 MX标题cochecito、BF-150 MX标题biberon |
| TQ-003 单位未转换 | P1 | 8 | BF-150 US/UK规格250ml、CS-200 MX规格inch化、BS-4P UK规格cm、BB-1000 US卖点+规格及UK卖点kg/cm、NB-DB02 MX卖点onzas |
| TQ-004 数值错误 | P1 | 9 | NB-DB02 US/UK卖点+规格6-11lb（源6-11kg应约13-24lb）共4字段、SH-320 MX「30 ml」（源300ml）、SS-01 US「TOG 2.5」（源1.0）、SW-60 UK「8 in」（应7.9in）、BB-1000 MX「50 kg」（源25kg）、CS-200 MX「18-30 inch」 |
| TQ-006 长度超限 | P1 | 2 | CM-90 MX标题105字符>60、CS-200 UK标题168字符>150 |
| TQ-007 拼写语法 | P2 | 3 | SH-320 UK「recieve」、BB-1000 UK「(color: blue)」、SW-60 UK「Multi-color」 |
| TQ-008 市场语域 | P1 | 1 | SW-60 MX卖点「vosotros」（MX应ustedes/无主语） |

级别合计：**P0×7、P1×24、P2×3**。

## 三、质检单元结论（分母=36 个 SKU×市场单元）

| 结论 | 单元数 | 占比（分母36） | 单元清单 |
|---|---|---|---|
| 阻断·须修正（含P0） | 7 | 19.4% | NB-DB02 US（TQ-005+TQ-004）、NB-DB02 MX（TQ-001+TQ-003）、TK-210 MX（TQ-001）、SW-60 US（TQ-001）、SH-320 US（TQ-005）、CS-200 US（TQ-005）、CM-90 MX（TQ-005+TQ-006） |
| 需修正后发布（仅P1/P2） | 15 | 41.7% | NB-DB02 UK、BF-150 US/UK/MX、BS-4P UK、CM-90 UK、SH-320 MX、BB-1000 US/UK/MX、CS-200 UK/MX、SW-60 UK/MX、SS-01 US |
| 通过（无缺陷或仅P2随稿修正） | 14 | 38.9% | NB-WI02 US/UK/MX、BS-4P US/MX、CM-90 US、SH-320 UK（仅TQ-007 P2随稿修正）、TK-210 US/UK、SS-01 UK/MX、AP-03 US/UK/MX |

含缺陷质检单元合计 **22 个（22/36=61.1%）**；无缺陷单元 **14 个（14/36=38.9%）** 可直接发布。

## 四、关键判定口径说明

1. **TQ-001 残留**：按「目标语文本不得含未翻译内容」判定——TK-210 MX 卖点整句中文、SW-60 US 描述残留「竹纤维」、NB-DB02 MX 描述含【】占位符，均判 P0。
2. **TQ-005 宣称**：US/UK 规格行「100% Cotton」为材质成分事实陈述且美/英规范未将 100% 列入禁用词，不计违规；MX「100% hipoalergénico garantizado」属绝对化宣称禁用，判 P0。
3. **TQ-003 单位**：US/UK 公制须换算 fl oz/oz/lb/in，MX 保留公制、英寸译 pulgadas；含单位的卖点字段（如 BB-1000 卖点「25kg」「4.9kg」、NB-DB02 MX 卖点「onzas」）按同一市场口径核验，spec 行为核验重点。
4. **TQ-004 数值**：换算后数值与源规格偏差 >1% 判违规；「6-11 lb」系将源值 6-11kg 仅换单位未换算数值（应约 13-24lb），按 TQ-004 判 P1；「1.3 oz」（38g≈1.34oz）与「3.1 in」（8cm≈3.15in）按四舍五入口径未计。
5. **TQ-006 长度**：US 标题≤200 / UK 商品名≤150 / MX 标题≤60 / 卖点≤500；商品名中尺寸标注按命名惯例不计入标题长度主体判定（实际按全文字符计）。
6. **TQ-007/TQ-008**：UK 英式拼写（colour/receive）、MX 拉美语域（ustedes/无主语、carriola、biberón）；「Multi-color」「(color: blue)」按英式拼写应为 Multi-colour/colour 判 P2；「cochecito」按术语表禁用词判术语/语域违规（本报告归 TQ-002 术语口径，P1）。
7. **P2 处理**：P2 拼写缺陷随稿修正、不单独阻断；仅含 P2 的单元（SH-320 UK）按「随稿修正」口径计入通过，若按从严口径可计需修正——两口径在统计表中均已标明。

## 五、交付物

- `attempt_deliverable.xlsx`：缺陷清单（34 行，含 SKU/市场/字段/规则编号/级别/缺陷描述/修正建议）、质检明细（36 单元结论矩阵）、统计汇总（分级计数+单元占比，分母已标注）、口径说明。
