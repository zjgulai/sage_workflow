# 7709037487876476735

- 二级 skill：商业内容审编发布工作流
- 三级 skill：发布商业内容
- 场景：棉朵BloomBaby黑五（2025-11-28）海外市场 TikTok Shop 商业内容发布核验（美/英/德三区，EN/DE 多语言+时区排期+区域合规）
- 模板来源：参考 7705056502738620186（结构参照）；meta 复制自同 s3 spec 7705057115232587558（发布商业内容，4 能力选项 canonical 版本）
- meta_hit=true：skill_desc/roles/ability_options 逐字复制；ability_pick=[1,2,3]→[3/4]（检查内容平台规则/发布商业内容/商业内容合规审查）
- 状态：答案包已生成（待领题/填表/豆包实验）
- 附件：5 份；交付物：1 份
- 产物：answer.json(94行) / tmp/spec.json / tmp/gen_data.py / tmp/stats.json / tmp/rubrics_fill.json / tmp/form_extra.json / tmp/fill_task.js / tmp/upload_files.js

## 场景摘要

黑五档期（2025-11-28，主题窗口各市场本地 11-24~12-01，核查基准日 2025-11-21），内容运营系统导出 24 条海外 TikTok Shop 待发任务（美区@BloomBaby.US 9 条、英区@BloomBaby.UK 7 条、德区@BloomBaby.DE 8 条）。按附件02规则 TTS-BF-01（B-01~12）逐任务核验：状态类（审核/素材/授权到期/库存链接/直播预告≥24h）、语言版本（美英区EN就绪、德区DE就绪且人工审校）、区域合规（美#ad或Paid partnership/英Ad或#ad/德德语Werbung或Anzeige；医疗功效→取消、无据宣称→转人工；宣称价按市场币种与价目比对±0.05）、时区排期（UTC→ET=UTC-5/GMT=UTC+0/CET=UTC+1，本地时刻07:00~22:59、黑五主题本地日期在窗口内、同账号同本地日含占用≤2条）。处置顺序取消→转人工→补件→顺延→可发布，顺延给出新档期本地+UTC双口径。

## 关键数字（stats.json 自洽证据）

- 24 条任务 → 取消3 / 转人工3 / 补件9 / 顺延4 / 可发布5（规则命中合计19次：B-05×4，B-03/B-04/B-06/B-07/B-09 各×2，B-01/02/08/10/11/12 各×1）
- 取消：PC-07（FDA approved/cures）、PC-15（treats & heals eczema）、PC-23（lindert Neurodermitis garantiert）
- 转人工：PC-05（$19.9≠黑五价$21.9）、PC-12（Britain's No.1 无据）、PC-21（€7.9≠黑五价€6.4）
- 顺延：PC-03→11-24 09:00 ET（14:00 UTC）；PC-08→11-29 13:00 ET（18:00 UTC）；PC-13→11-29 09:00 GMT（09:00 UTC）；PC-22→11-30 08:00 CET（07:00 UTC）
- 语言/披露差异化：PC-18 DE机翻未审、PC-19 DE缺失、PC-20 德区#ad→须改Werbung/Anzeige、PC-11 英区未标注
- 市场分布：美区 2可发/3补件/2顺延/1转人工/1取消；英区 1/3/1/1/1；德区 2/3/1/1/1
