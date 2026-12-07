#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import importlib.util
spec = importlib.util.spec_from_file_location("model", "/Users/pray/project/xpert/answers/7709037526645149459/work/model.py")
m = importlib.util.module_from_spec(spec); spec.loader.exec_module(m)

from decimal import Decimal, ROUND_HALF_UP
def r2(x): return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
def r0(x): return float(Decimal(str(x)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))

for pname, pol in [("A轻小18%", m.policyA), ("B轻小20%", m.policyB)]:
    out = m.run(pol)
    sel = [r for r in out.values() if r["status"] == "入选"]
    for qty_mode in ["精确", "预测取整", "基准预测均取整"]:
        for price_mode in ["促销价四舍五入", "促销价不折零"]:
            give = 0.0; gmv=0.0
            for r in sel:
                d = r["exec_disc"]
                promo_raw = r["price"] * (1 - d)
                promo = r2(promo_raw) if price_mode == "促销价四舍五入" else promo_raw
                base = r["daily"] * 14
                fc = base * r["mult"]
                if qty_mode == "预测取整":
                    fc = r0(fc)
                elif qty_mode == "基准预测均取整":
                    base = r0(base); fc = r0(base * r["mult"])
                give += (r["price"] - promo) * fc
                gmv += promo * fc
            print(f"{pname} | 销量:{qty_mode:7} | {price_mode}: 让利={give:9.2f}  GMV={gmv:10.2f}")
    print()
