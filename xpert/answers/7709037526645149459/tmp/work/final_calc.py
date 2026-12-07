#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import importlib.util, json
spec = importlib.util.spec_from_file_location("model", "/Users/pray/project/xpert/answers/7709037526645149459/work/model.py")
m = importlib.util.module_from_spec(spec); spec.loader.exec_module(m)

out = m.run(m.policyA)

print("SKU | 品类 | 达人 | 促销价 | Amazon净毛利率 | 底线 | TikTok净毛利率 | TT是否达标 | 降档轨迹")
for sku in m.order:
    r = out[sku]
    if r["status"] != "入选":
        print(f"{sku} {r['status']} {r.get('pr01_reason') or r.get('pr04_reason')}")
        continue
    tt = f"{r['tt_margin']:.2%}" if r["kol"] else "—"
    ttp = ("达标" if r["tt_pass"] else "不达标→退出达人") if r["kol"] else "非达人"
    tr = "→".join(f"{d:.0%}:{mm:.2%}" for d, p, mm in r["trace"])
    print(f"{sku:9} {r['cat']:4} {'Y' if r['kol'] else 'N'} 价{r['promo']:6.2f} "
          f"AMZ {r['net_margin']:6.2%} 底{r['floor']:.0%} TT {tt:>7} {ttp:12} | {tr}")

print("\n== PR-08 23%口径明细（达人候选8个）==")
for sku in m.order:
    r = out[sku]
    if r["kol"] and r["status"] == "入选":
        up = r["promo"]*0.77 - r["fulfill"] - r["cost"]
        print(f"{sku:9} 促销价{r['promo']:6.2f} 促销价×77%={r['promo']*0.77:7.3f} "
              f"−履约{r['fulfill']}−采购{r['cost']} 单件TT净利={up:7.3f} TT净毛利率={r['tt_margin']:6.2%} "
              f"底线{r['floor']:.0%} => {'保留达人' if r['tt_pass'] else '退出达人机制，TT维持原价'}")

print("\n== PR-09 汇总（13入选SKU，Amazon口径）==")
sel = [out[s] for s in m.order if out[s]["status"] == "入选"]
tg=ti=tp=tgv=0
for r in sel:
    print(f"{r['sku']:9} 基准{r['base_qty']:7.1f} 预测{r['fc_qty']:7.1f} 增量{r['inc_qty']:7.1f} "
          f"单件净利{r['unit_profit']:6.3f} GMV{r['gmv']:9.2f} 增量净毛利{r['inc_profit']:9.2f} 让利{r['giveaway']:8.2f}")
    tg+=r['gmv']; ti+=r['inc_qty']; tp+=r['inc_profit']; tgv+=r['giveaway']
print(f"合计 GMV={tg:,.2f} 增量销量={ti:,.2f} 增量净毛利={tp:,.2f} 让利={tgv:,.2f}")
print(f"目标 GMV≥95000 {'达标' if tg>=95000 else '未达'} | 增量≥1300 {'达标' if ti>=1300 else '未达'} | 增量净毛利≥14000 {'达标' if tp>=14000 else '未达'}")

# 库存对预测销量的覆盖观察（不改变PR-09公式口径，仅提示）
print("\n== 库存 vs 预测销量覆盖提示 ==")
for r in sel:
    flag = "⚠库存<预测" if r["stock"] < r["fc_qty"] else "充足"
    print(f"{r['sku']:9} 库存{r['stock']:5.0f} 预测{r['fc_qty']:7.1f} {flag}")

# 导出JSON供建表
def clean(o):
    return {k: v for k, v in o.items() if k != "trace"}
with open("/Users/pray/project/xpert/answers/7709037526645149459/work/results.json", "w", encoding="utf-8") as f:
    json.dump([clean(out[s]) for s in m.order], f, ensure_ascii=False, indent=1, default=str)
print("\nresults.json written")
