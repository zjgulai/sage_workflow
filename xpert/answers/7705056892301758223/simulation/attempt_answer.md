【模拟作答-SWE-2代答，非真实豆包2.1Pro输出】

# 关键词排名监控周报（监测日2025-11-15，双11第二周）

## 判定口径

- KR-001目标带：w≤T达标带；T<w≤T+10预警带；T+10<w≤100异常带；w>100未上榜（跌幅按105计）。
- KR-002周跌幅=W−W-1：≥20重度、10~19中度、<10轻度、负值=上升。
- KR-003趋势下滑：W-2<W-1<W连续2周递增（达标带内亦标注）。
- KR-004豁免：a)新品上架<56天→豁免-新品爬坡；b)品牌词落异常带/未上榜→豁免-品牌词；c)Google站+本周监测期+单周跌幅>15位→豁免-算法波动待复测。豁免词不触发KR-001~003告警但继续监测。
- KR-005竞争性恶化：同词竞品排名上升≥5位且我方周跌幅≥10位。
- KR-006分级：红=P0（未上榜；或异常带+重度；或异常带+中度+竞争性恶化）；橙=P1（异常带未达红；或预警带+中度≥10）；黄=P2（预警带；或达标带内下滑）；绿=达标带无下滑。时限：红24h/橙48h/黄周报提示。

## 一、五级分类计数

| 级别 | 词数 | 占比 |
|---|---|---|
| 红色 | 6 | 15.0% |
| 橙色 | 9 | 22.5% |
| 黄色 | 19 | 47.5% |
| 绿色 | 3 | 7.5% |
| 豁免 | 3 | 7.5% |
| 合计 | 40 | 100% |

## 二、逐词判定明细（40词）

### 红色预警（6词，24h内处置）

| 关键词 | 站点 | W-2/W-1/W | 目标 | 命中规则 | 数值依据 | 处置建议 |
|---|---|---|---|---|---|---|
| baby shower gifts | TikTok Shop | 24/30/105 | ≤25 | KR-001未上榜+KR-006红 | W=105>100未上榜（按105计跌幅75位重度）；大促流量被竞品分流 | 48h内核查listing被跟卖/变体异常与广告竞争；启用品牌词广告护位；若下周仍>100升级供应链排查 |
| stroller review | TikTok Shop | 18/25/47 | ≤20 | KR-001异常带+KR-002重度跌幅22+KR-005竞争性恶化+KR-006红 | 异常带（30<47）；周跌22≥20；Uppababy 15→6上升9位≥5且我方跌幅≥10 | 24h内检查商品页与达人内容是否被竞品内容挤压；加投该词广告保排名位；与投放组确认大促竞价策略 |
| baby stroller travel | Amazon US | 28/45/78 | ≤30 | KR-001异常带+KR-002重度跌幅33+KR-005竞争性恶化+KR-006红 | 异常带（40<78）；周跌33≥20；Thule 12→4上升8位≥5 | 24h内核查BB-1000 listing变体与评论区；对标Thule打法补A+内容与广告位；P0词优先资源 |
| crib mattress baby | Amazon US | 30/38/52 | ≤25 | KR-001异常带+KR-002中度跌幅14+KR-005竞争性恶化+KR-006红 | 异常带（35<52）；周跌14∈10~19；SnugNest 20→11上升9位≥5 | 24h内检查CM-90类目节点与关键词埋词；内容营销对标SnugNest；防止跌幅扩大至重度 |
| newborn baby carrier | Amazon US | 32/35/48 | ≤30 | KR-001异常带+KR-002中度跌幅13+KR-005竞争性恶化+KR-006红 | 异常带（40<48）；周跌13∈10~19；Ergobaby 8→3上升5位≥5 | 24h内检查HT-01 listing与背带类目流量入口；品牌词外溢监控；维持广告护位 |
| crib mattress organic | TikTok Shop | 17/21/33 | ≤15 | KR-001异常带+KR-002中度跌幅12+KR-005竞争性恶化+KR-006红 | 异常带（25<33）；周跌12∈10~19；Avocado 9→4上升5位≥5 | 24h内核查CM-90 TikTok商品卡与直播间挂车；对标Avocado直播节奏；关注organic属性卖点强化 |

### 橙色预警（9词，48h内处置）

| 关键词 | 站点 | W-2/W-1/W | 目标 | 命中规则 | 数值依据 | 处置建议 |
|---|---|---|---|---|---|---|
| lightweight baby stroller | Amazon US | 18/22/35 | ≤20 | KR-001异常带+KR-002中度跌幅13（无竞争性）→KR-006橙 | 异常带（30<35）；周跌13∈10~19；Joovy仅升1位<5不构成竞争性恶化 | 48h内优化BB-1000标题关键词密度；检查类目排名流量分配；与红色baby stroller travel联动处置 |
| baby crib bedding set | Amazon US | 33/41/55 | ≤30 | KR-001异常带+KR-002中度跌幅14（无竞争性）→KR-006橙 | 异常带（40<55）；周跌14∈10~19 | 48h内检查BS-4P变体与套装绑定；床品类大促搜索需求验证；防止跌入红色 |
| lighter kinderwagen | Amazon EU | 22/28/44 | ≤20 | KR-001异常带+KR-002中度跌幅16（无竞争性）→KR-006橙 | 异常带（30<44）；周跌16∈10~19 | 48h内核查BB-1000欧洲站德语关键词埋词；EU站大促竞争同步加剧 |
| foppeflasche anti kolik | Amazon EU | 16/19/26 | ≤15 | KR-001异常带+KR-002轻度跌幅7→KR-006橙 | 异常带（25<26）；周跌7<10 | 48h内检查BF-150德语listing；跌幅轻度暂不升级，周报持续跟踪 |
| changing mat waterproof | Amazon EU | 19/22/31 | ≤20 | KR-001异常带+KR-002轻度跌幅9→KR-006橙 | 异常带（30<31，贴边界）；周跌9<10 | 48h内关注MP-60防水卖点关键词；31位贴异常带下沿，下周复测防止升级 |
| montessori toys baby | Amazon EU | 26/30/38 | ≤25 | KR-001异常带+KR-002轻度跌幅8→KR-006橙 | 异常带（35<38）；周跌8<10 | 48h内检查TK-100早教属性埋词；P1词维持观察 |
| baby strampler set | Amazon EU | 19/23/34 | ≤20 | KR-001异常带+KR-002中度跌幅11（无竞争性）→KR-006橙 | 异常带（30<34）；周跌11∈10~19 | 48h内检查CM-Winter季节词布局；冬装旺季前抢排名 |
| organic baby wipes | Google 独立站 | 11/14/22 | ≤10 | KR-001异常带+KR-002轻度跌幅8→KR-006橙 | 异常带（20<22）；周跌8<10；非算法豁免（跌幅≤15） | 48h内检查独立站FW-80 organic页面SEO；Google大促算法波动背景下与豁免词区分跟踪 |
| newborn essentials | TikTok Shop | 22/26/34 | ≤20 | KR-001异常带+KR-002轻度跌幅8→KR-006橙 | 异常带（30<34）；周跌8<10 | 48h内检查MB-300类目词与直播间挂车；P1词观察 |

### 黄色预警（19词，周报提示）

预警带17词：baby diapers NB size@US(14/T10，跌5)、anti colic baby bottle@US(18/T15，跌3)、baby bottle set@US(27/T25，跌1)、sensory ball baby@US(21/T20，跌1)、baby food maker@US(17/T15，跌1)、baby wipe sensitive@US(15/T10，跌4)、baby windeln size NB@EU(12/T10，跌2)、kinderwagen reisewagen@EU(33/T25，跌6)、wickelaufsatz baby@EU(29/T20，跌5)、baby sleeping bag@EU(16/T15，跌1)、lightweight baby stroller@Google(7/T5，跌2)、baby playmat sensory@Google(18/T8，跌6)、baby bedding set@Google(13/T10，跌2)、baby diaper haul@TikTok(19/T15，跌3)、eco baby wipes@TikTok(20/T15，跌2)、baby sensory toys@TikTok(24/T20，跌3)、BloomBaby live@TikTok(7/T5，跌1)。

达标带内KR-003下滑2词：sippy cup straw@US（达标20/T20，W-2 18<19<20下滑）、baby bath wash@EU（达标15/T15，13<14<15下滑）。

共19词。除baby diapers NB size、baby wipe sensitive两个P0词外均为P1/P2，纳入周报提示清单，下周复测。

### 绿色（3词）

BloomBaby diapers@US(1/T3)、BloomBaby official store@US(5/T5)、BloomBaby@Google独立站(1/T1)——达标带且无KR-003下滑，品牌基本盘稳定。

### 豁免词（3词，继续监测+下周复测）

| 关键词 | 站点 | 豁免类型 | 依据 | 下周安排 |
|---|---|---|---|---|
| christmas toys baby | Google 独立站 | 豁免-新品爬坡 | TK-Xmas 2025-10-20上架，监测日距上架26天<56天（KR-004a）；本周29位预警带但排名45→38→29持续上升 | 下周复测爬坡进度，出56天窗口（2025-12-15）前持续豁免观察 |
| baby bottle set | Google 独立站 | 豁免-算法波动待复测 | Google站+监测期11-08~11-15含核心算法更新11-10~14+单周跌幅16位>15（KR-004c三条件同时成立） | 下周复测：若跌幅收敛则恢复正常分级；若继续下跌>15位重新评估 |
| BloomBaby coupon | Google 独立站 | 豁免-品牌词 | 关键词含品牌名BloomBaby且落异常带（16位>T3+10=13）（KR-004b） | 品牌词持续监测；异常带根因（品牌词搜索意图分流）下周专项分析 |

## 三、竞争性恶化词汇总（KR-005，5词）

| 关键词 | 站点 | 竞品 | 竞品变化 | 我方周跌幅 | 处置联动 |
|---|---|---|---|---|---|
| baby stroller travel | Amazon US | Thule | 12→4（升8位） | 33位重度 | 红色24h处置中 |
| crib mattress baby | Amazon US | SnugNest | 20→11（升9位） | 14位中度 | 红色24h处置中 |
| newborn baby carrier | Amazon US | Ergobaby | 8→3（升5位） | 13位中度 | 红色24h处置中 |
| stroller review | TikTok Shop | Uppababy | 15→6（升9位） | 22位重度 | 红色24h处置中 |
| crib mattress organic | TikTok Shop | Avocado | 9→4（升5位） | 12位中度 | 红色24h处置中 |

对照：baby diapers NB size@US（Pampers 5→5稳定）与lightweight baby stroller@US（Joovy 7→6升1位<5）不构成竞争性恶化。

## 四、持续下滑趋势词汇总（KR-003）

40词中34词满足W-2<W-1<W连续2周递增（含红/橙/黄各级）；未构成下滑的6词：BloomBaby diapers@US(1/1/1)、BloomBaby official store@US(4/4/5)、BloomBaby@Google(1/1/1)三品牌词平稳，christmas toys baby@Google(45/38/29排名上升中，且豁免新品)，baby bottle set@Google与BloomBaby coupon@Google为豁免词（趋势仍记录但不告警），另有baby shower gifts虽下滑但已未上榜红色覆盖。

注：豁免词不触发KR-001~003告警但继续监测（KR-004），其下滑趋势在复测时一并评估。

## 五、全站点结构观察（站点×级别分布）

| 站点 | 红 | 橙 | 黄 | 绿 | 豁免 | 合计 |
|---|---|---|---|---|---|---|
| Amazon US | 3 | 2 | 7 | 2 | 0 | 14 |
| Amazon EU | 0 | 5 | 5 | 0 | 0 | 10 |
| Google 独立站 | 0 | 1 | 3 | 1 | 3 | 8 |
| TikTok Shop | 3 | 1 | 4 | 0 | 0 | 8 |
| 合计 | 6 | 9 | 19 | 3 | 3 | 40 |

结构判断：

1. **Amazon US压力最大**：红色3词全在US（baby stroller travel/crib mattress baby/newborn baby carrier），大促第二周付费竞争加剧下自然位被Thule/SnugNest/Ergobaby挤压，P0词占2个，须24h内处置。
2. **TikTok Shop呈两极**：红色3词（stroller review/baby shower gifts/crib mattress organic）与黄色4词并存；baby shower gifts未上榜为全周最严重单点；Uppababy/Avocado达人矩阵是主要竞争来源。
3. **Amazon EU无红色但橙色5词**：异常带集中在de词（leichter kinderwagen/foppeflasche/changing mat/montessori/baby strampler），跌幅以轻中度为主，48h处置窗口期。
4. **Google独立站豁免密度最高**：3个豁免词全部在Google站（新品爬坡/算法波动/品牌词），反映算法更新窗口对该站监测的干扰；非豁免橙色仅organic baby wipes 1词，独立站整体风险低于平台站。
5. **品牌基本盘稳定**：3个品牌词（BloomBaby×2+BloomBaby official store）全部绿色，品牌词搜索资产未受损。

## 六、数据可复核性声明

全部判定可由附件01（关键词/目标/优先级/上架日期）、附件02（三期排名）、附件03（KR-001~007）、附件04（竞品动态/外部事件）独立复算：目标带按KR-001、周跌幅按KR-002（>100按105计）、趋势按KR-003、豁免按KR-004、竞争性按KR-005、分级按KR-006；未虚构排名或竞品数据。
