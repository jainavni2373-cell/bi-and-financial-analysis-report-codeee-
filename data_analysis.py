"""
data_analysis.py
────────────────
All data analysis performed on SampleSuperstore__1_.csv to produce
the figures used in the BI & Supply Chain Analytics Report.

Run from the same directory as the CSV:
    python3 data_analysis.py

Requires only Python standard library (csv, collections).
"""

import csv
from collections import defaultdict

# ─── LOAD DATA ────────────────────────────────────────────────────────────────

rows = []
with open('SampleSuperstore__1_.csv', encoding='utf-8-sig') as f:
    reader = csv.DictReader(f)
    for row in reader:
        rows.append(row)

print(f"Total rows loaded: {len(rows)}")
print(f"Columns: {list(rows[0].keys())}\n")


# ─── 1. COMPANY-WIDE KPIs ─────────────────────────────────────────────────────

total_sales  = sum(float(r['Sales'])  for r in rows)
total_profit = sum(float(r['Profit']) for r in rows)
total_qty    = sum(int(r['Quantity']) for r in rows)

print("=" * 60)
print("1. COMPANY-WIDE KPIs")
print("=" * 60)
print(f"  Total Revenue : ${total_sales:>12,.2f}")
print(f"  Total Profit  : ${total_profit:>12,.2f}")
print(f"  Profit Margin : {total_profit/total_sales*100:>11.2f}%")
print(f"  Total Qty     : {total_qty:>12,}")
print(f"  Total Orders  : {len(rows):>12,}\n")


# ─── 2. BY CATEGORY ───────────────────────────────────────────────────────────

cat = defaultdict(lambda: [0.0, 0.0, 0])
for r in rows:
    c = r['Category']
    cat[c][0] += float(r['Sales'])
    cat[c][1] += float(r['Profit'])
    cat[c][2] += 1

print("=" * 60)
print("2. BY CATEGORY")
print("=" * 60)
print(f"  {'Category':<20} {'Revenue':>12} {'Profit':>10} {'Margin':>8} {'Orders':>7}")
print(f"  {'-'*20} {'-'*12} {'-'*10} {'-'*8} {'-'*7}")
for c, d in sorted(cat.items(), key=lambda x: x[1][1], reverse=True):
    print(f"  {c:<20} ${d[0]:>11,.0f} ${d[1]:>9,.0f} {d[1]/d[0]*100:>7.1f}% {d[2]:>7}")
print()


# ─── 3. BY SUB-CATEGORY ───────────────────────────────────────────────────────

subcat = defaultdict(lambda: [0.0, 0.0, 0])
for r in rows:
    s = r['Sub-Category']
    subcat[s][0] += float(r['Sales'])
    subcat[s][1] += float(r['Profit'])
    subcat[s][2] += 1

print("=" * 60)
print("3. BY SUB-CATEGORY (sorted by profit)")
print("=" * 60)
print(f"  {'Sub-Category':<20} {'Revenue':>12} {'Profit':>10} {'Margin':>8}")
print(f"  {'-'*20} {'-'*12} {'-'*10} {'-'*8}")
for s, d in sorted(subcat.items(), key=lambda x: x[1][1]):
    print(f"  {s:<20} ${d[0]:>11,.0f} ${d[1]:>9,.0f} {d[1]/d[0]*100:>7.1f}%")
print()


# ─── 4. BY REGION ─────────────────────────────────────────────────────────────

reg = defaultdict(lambda: [0.0, 0.0, 0])
for r in rows:
    reg[r['Region']][0] += float(r['Sales'])
    reg[r['Region']][1] += float(r['Profit'])
    reg[r['Region']][2] += 1

print("=" * 60)
print("4. BY REGION")
print("=" * 60)
print(f"  {'Region':<12} {'Revenue':>12} {'Profit':>10} {'Margin':>8} {'Orders':>7} {'Profit/Order':>13}")
print(f"  {'-'*12} {'-'*12} {'-'*10} {'-'*8} {'-'*7} {'-'*13}")
for reg_name, d in sorted(reg.items(), key=lambda x: x[1][1], reverse=True):
    ppo = d[1] / d[2]
    print(f"  {reg_name:<12} ${d[0]:>11,.0f} ${d[1]:>9,.0f} {d[1]/d[0]*100:>7.1f}% {d[2]:>7} ${ppo:>11.2f}")
print()


# ─── 5. DISCOUNT BUCKET ANALYSIS ─────────────────────────────────────────────

disc_buckets = defaultdict(lambda: [0.0, 0.0, 0])
for r in rows:
    disc = float(r['Discount'])
    if disc == 0:
        bucket = '0%  (No Discount)'
    elif disc <= 0.20:
        bucket = '1-20% (Low)'
    elif disc <= 0.40:
        bucket = '21-40% (Medium)'
    else:
        bucket = '41%+  (Deep)'
    disc_buckets[bucket][0] += float(r['Sales'])
    disc_buckets[bucket][1] += float(r['Profit'])
    disc_buckets[bucket][2] += 1

print("=" * 60)
print("5. DISCOUNT BUCKET ANALYSIS")
print("=" * 60)
order = ['0%  (No Discount)', '1-20% (Low)', '21-40% (Medium)', '41%+  (Deep)']
print(f"  {'Bucket':<22} {'Revenue':>12} {'Profit':>10} {'Margin':>9} {'Orders':>7}")
print(f"  {'-'*22} {'-'*12} {'-'*10} {'-'*9} {'-'*7}")
for b in order:
    d = disc_buckets[b]
    if d[2] > 0:
        print(f"  {b:<22} ${d[0]:>11,.0f} ${d[1]:>9,.0f} {d[1]/d[0]*100:>8.1f}% {d[2]:>7}")

# Orders above 20% discount total
loss_profit = disc_buckets['21-40% (Medium)'][1] + disc_buckets['41%+  (Deep)'][1]
loss_sales  = disc_buckets['21-40% (Medium)'][0] + disc_buckets['41%+  (Deep)'][0]
loss_orders = disc_buckets['21-40% (Medium)'][2] + disc_buckets['41%+  (Deep)'][2]
print(f"\n  Orders with discount > 20% combined:")
print(f"    Count   : {loss_orders:,}")
print(f"    Revenue : ${loss_sales:,.0f}")
print(f"    Profit  : ${loss_profit:,.0f}  ← total value being destroyed")
print()


# ─── 6. WHAT-IF: CAP DISCOUNTS AT 20% ────────────────────────────────────────

print("=" * 60)
print("6. WHAT-IF SCENARIO: DISCOUNT CAP AT 20%")
print("=" * 60)
baseline = total_profit
print(f"  Baseline total profit                  : ${baseline:>10,.0f}")
print()

for label, retention in [("Optimistic  (80% retention)", 0.80),
                          ("Conservative (50% retention)", 0.50),
                          ("Pessimistic  (20% retention)", 0.20)]:
    # Revenue lost = (1 - retention) × sales from high-disc orders
    revenue_lost   = (1 - retention) * loss_sales
    # Profit recovered = losses eliminated × retention fraction
    profit_recovered = abs(loss_profit) * retention
    projected = baseline + profit_recovered
    delta_pct  = (projected - baseline) / baseline * 100
    print(f"  {label}")
    print(f"    Retained orders profit recovered : ${profit_recovered:>8,.0f}")
    print(f"    Projected total profit           : ${projected:>8,.0f}  ({delta_pct:+.1f}% vs baseline)")
    print()


# ─── 7. FURNITURE DISCOUNT DEEP DIVE ─────────────────────────────────────────

furn = defaultdict(lambda: [0.0, 0.0, 0])
for r in rows:
    if r['Category'] == 'Furniture':
        disc = float(r['Discount'])
        if disc == 0:
            b = 'No Discount'
        elif disc <= 0.20:
            b = '1-20%'
        else:
            b = '21%+'
        furn[b][0] += float(r['Sales'])
        furn[b][1] += float(r['Profit'])
        furn[b][2] += 1

print("=" * 60)
print("7. FURNITURE — DISCOUNT DEEP DIVE")
print("=" * 60)
for b in ['No Discount', '1-20%', '21%+']:
    d = furn[b]
    print(f"  {b:<14} Sales=${d[0]:>9,.0f}  Profit=${d[1]:>9,.0f}  "
          f"Margin={d[1]/d[0]*100:>7.1f}%  Orders={d[2]}")
print()


# ─── 8. TABLES SUB-CATEGORY BREAKDOWN ────────────────────────────────────────

tables_disc = defaultdict(lambda: [0.0, 0.0, 0])
for r in rows:
    if r['Sub-Category'] == 'Tables':
        disc = float(r['Discount'])
        if disc == 0:
            b = 'No Discount'
        elif disc <= 0.20:
            b = '1-20%'
        else:
            b = '21%+'
        tables_disc[b][0] += float(r['Sales'])
        tables_disc[b][1] += float(r['Profit'])
        tables_disc[b][2] += 1

print("=" * 60)
print("8. TABLES — DISCOUNT BREAKDOWN")
print("=" * 60)
for b in ['No Discount', '1-20%', '21%+']:
    d = tables_disc[b]
    if d[2] > 0:
        print(f"  {b:<14} Sales=${d[0]:>9,.0f}  Profit=${d[1]:>9,.0f}  Orders={d[2]}")
print()


# ─── 9. CENTRAL REGION — WORST SUB-CATEGORIES ────────────────────────────────

cent_sub = defaultdict(lambda: [0.0, 0.0])
for r in rows:
    if r['Region'] == 'Central':
        s = r['Sub-Category']
        cent_sub[s][0] += float(r['Sales'])
        cent_sub[s][1] += float(r['Profit'])

print("=" * 60)
print("9. CENTRAL REGION — BOTTOM 5 SUB-CATEGORIES BY PROFIT")
print("=" * 60)
for s, d in sorted(cent_sub.items(), key=lambda x: x[1][1])[:5]:
    print(f"  {s:<20} Sales=${d[0]:>9,.0f}  Profit=${d[1]:>9,.0f}")
print()


# ─── 10. SHIPPING MODE ────────────────────────────────────────────────────────

ship = defaultdict(lambda: [0.0, 0.0, 0])
for r in rows:
    ship[r['Ship Mode']][0] += float(r['Sales'])
    ship[r['Ship Mode']][1] += float(r['Profit'])
    ship[r['Ship Mode']][2] += 1

print("=" * 60)
print("10. SHIPPING MODE PERFORMANCE")
print("=" * 60)
print(f"  {'Ship Mode':<16} {'Revenue':>12} {'Profit':>10} {'Margin':>8} {'Orders':>7} {'Share':>7}")
print(f"  {'-'*16} {'-'*12} {'-'*10} {'-'*8} {'-'*7} {'-'*7}")
for s, d in sorted(ship.items(), key=lambda x: x[1][1], reverse=True):
    share = d[2] / len(rows) * 100
    print(f"  {s:<16} ${d[0]:>11,.0f} ${d[1]:>9,.0f} {d[1]/d[0]*100:>7.1f}% {d[2]:>7} {share:>6.1f}%")
print()


# ─── 11. CUSTOMER SEGMENT ─────────────────────────────────────────────────────

seg = defaultdict(lambda: [0.0, 0.0])
for r in rows:
    seg[r['Segment']][0] += float(r['Sales'])
    seg[r['Segment']][1] += float(r['Profit'])

print("=" * 60)
print("11. CUSTOMER SEGMENT PERFORMANCE")
print("=" * 60)
for s, d in sorted(seg.items(), key=lambda x: x[1][1], reverse=True):
    print(f"  {s:<14} Revenue=${d[0]:>10,.0f}  Profit=${d[1]:>9,.0f}  Margin={d[1]/d[0]*100:.1f}%")
print()


# ─── 12. TOP / BOTTOM STATES ──────────────────────────────────────────────────

state = defaultdict(lambda: [0.0, 0.0])
for r in rows:
    state[r['State']][0] += float(r['Sales'])
    state[r['State']][1] += float(r['Profit'])

print("=" * 60)
print("12. STATE-LEVEL PERFORMANCE")
print("=" * 60)
print("  Top 5 States by Profit:")
for s, d in sorted(state.items(), key=lambda x: x[1][1], reverse=True)[:5]:
    print(f"    {s:<25} Profit=${d[1]:>9,.0f}  Margin={d[1]/d[0]*100:.1f}%")

print("\n  Bottom 5 States by Profit:")
for s, d in sorted(state.items(), key=lambda x: x[1][1])[:5]:
    print(f"    {s:<25} Profit=${d[1]:>9,.0f}  Margin={d[1]/d[0]*100:.1f}%")

top2_profit = sum(d[1] for s, d in sorted(state.items(), key=lambda x: x[1][1], reverse=True)[:2])
print(f"\n  CA + NY combined profit : ${top2_profit:,.0f}")
print(f"  As % of total profit    : {top2_profit/total_profit*100:.1f}%")
print()


# ─── 13. TECHNOLOGY SUB-CATEGORIES ───────────────────────────────────────────

tech = defaultdict(lambda: [0.0, 0.0])
for r in rows:
    if r['Category'] == 'Technology':
        tech[r['Sub-Category']][0] += float(r['Sales'])
        tech[r['Sub-Category']][1] += float(r['Profit'])

print("=" * 60)
print("13. TECHNOLOGY — SUB-CATEGORY BREAKDOWN")
print("=" * 60)
for s, d in sorted(tech.items(), key=lambda x: x[1][1], reverse=True):
    print(f"  {s:<16} Sales=${d[0]:>9,.0f}  Profit=${d[1]:>9,.0f}  Margin={d[1]/d[0]*100:.1f}%")
print()

print("=" * 60)
print("Analysis complete.")
print("=" * 60)
