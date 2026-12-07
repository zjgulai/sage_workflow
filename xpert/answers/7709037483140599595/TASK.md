# 7709037483140599595

- 二级 skill：商品下架与召回协同工作流
- 三级 skill：执行商品渠道下架
- 场景：棉朵BloomBaby跨境多渠道分波次下架执行与残余曝光复核（Amazon/TTS/独立站多时区窗口，与 T5 全渠道同步下架差异化）
- 模板来源：参考 7709037367747661611（P2 spec-pending 包结构参照）；同 s3 无参考包
- meta_hit=false：skill_desc/roles/ability_options 留空、ability_pick=[]，领题后回填（spec-pending）
- 状态：答案包已生成（待领题/填表/豆包实验）
- 附件：5 份；交付物：1 份
- 产物：answer.json(94行) / tmp/spec.json / tmp/gen_data.py / tmp/stats.json / tmp/rubrics_fill.json / tmp/form_extra.json / tmp/fill_task.js / tmp/upload_files.js

## 场景摘要

召回事件 R-2026-0105-01（NB-DB02 批次 RK-20260105-01 金属异物一级召回）+ 合规事件 D-2026-0108-02（SW-60/BB-Rain EU GPSR RP 缺失）合并为执行指令 EX-2026-0108-01，覆盖 5 个跨境渠道站点 17 个在售 listing，按多时区低峰窗口分两波执行：W1 欧洲波（UTC 01-09 01:00-03:00 = CET 02:00-04:00，AMZ-EU 5 + SHOP-EU 3）先于 W2 美洲波（UTC 07:00-09:30 = EST 02:00-04:30 / PST 前日 23:00-01:30，AMZ-US 3 + TTS-US 3 + SHOP-US 3）。执行顺序 XC-01~08：T-1 前置冻结（库存隔离+推广暂停，截止 UTC 01-08 18:00）→ 分波次停用 → 前台不可购核验（窗口判定以平台回执落窗为准）→ T+6h 残余曝光首轮扫描（每 listing 6 点位=平台内 P1~P5+站外 P6）→ T+24h 复核清零（站外快照转外部跟踪不计清零率）。年货节（2026-01-10）前完成复核。

## 关键数字（stats.json 自洽证据）

- 范围：17 个 listing = 召回线 15（NB-DB02-S/M/L×5 站点）+ 合规线 2（SW-60、BB-Rain×AMZ-EU）；W1=8 / W2=9；在售保护抽检 NB-DB01-S/NB-DB03-M 无错杀
- 前置冻结：库存 17/17 合计 1,299 件（FBA欧洲 539 + FBA美西 440 + 德国海外仓 75 + 美东海外仓 245）；推广单元 22 个，T-1 完成 21，AMZ-US SP 组延迟补停（EX-02）
- 停用执行：17/17 完成率 100%；窗口内 16、超时 1（TTS-US-M「审核中」回执 09:55 超窗 +25min，EX-01）；SHOP-EU-S API 超时重试窗内闭环（EX-04）
- 残余曝光：T+6h 扫描 102 点位（17×6）命中 10 = 平台内 8（P1 索引 2 / P3 广告挂链 3 / P5 缓存 3）+ 站外快照 2；T+24h 平台内清零 7、残留 1（挂链 V-TTS-047 升级工单 WK-0110-01 48h SLA）、清零率 87.5%；站外 2 外部跟踪
- 异常：EX-01~04 分级处置，闭环 3 / 跟踪 1
