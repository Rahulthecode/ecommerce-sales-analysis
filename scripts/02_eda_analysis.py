# ================================================
# FILE 2: EXPLORATORY DATA ANALYSIS
# Project: E-Commerce Sales Analysis
# ================================================

import pandas as pd
import numpy as np

print("=" * 50)
print("   EXPLORATORY DATA ANALYSIS")
print("=" * 50)

# Load cleaned data
df = pd.read_excel(
    'outputs/reports/cleaned_data_python.xlsx'
)

# ── SECTION 1: KPI Summary ───────────────────────
print("\n💰 KEY PERFORMANCE INDICATORS")
print("-" * 40)

total_rev   = df['Amount'].sum()
total_ord   = len(df)
total_qty   = df['Quantity'].sum()
aov         = total_rev / total_ord
avg_rating  = df['Rating C'].mean()
avg_del     = df['Days to Deliver'].mean()
del_eff     = (
    len(df[df['Days to Deliver'] <= 3]) / 
    total_ord * 100
)

print(f"Total Revenue:        ${total_rev:>12,.2f}")
print(f"Total Orders:         {total_ord:>12,}")
print(f"Total Quantity:       {total_qty:>12,}")
print(f"Avg Order Value:      ${aov:>12,.2f}")
print(f"Avg Rating:           {avg_rating:>12.2f} / 5.0")
print(f"Avg Delivery:         {avg_del:>12.2f} days")
print(f"Delivery Efficiency:  {del_eff:>11.1f}%")

# ── SECTION 2: Monthly Analysis ─────────────────
print("\n📅 MONTHLY PERFORMANCE")
print("-" * 40)

monthly = df.groupby('Month_Name').agg(
    Revenue  = ('Amount',   'sum'),
    Orders   = ('TX ID',    'count'),
    Quantity = ('Quantity', 'sum'),
    Avg_AOV  = ('Amount',   'mean')
).reindex(['Jan', 'Feb', 'Mar'])

monthly['MoM_Growth'] = (
    monthly['Revenue'].pct_change() * 100
).round(2)

print(monthly.round(2).to_string())

# ── SECTION 3: Product Analysis ─────────────────
print("\n🏷️  PRODUCT ANALYSIS")
print("-" * 40)

products = df.groupby('Product').agg(
    Revenue    = ('Amount',   'sum'),
    Orders     = ('TX ID',    'count'),
    Quantity   = ('Quantity', 'sum'),
    Avg_Rating = ('Rating C', 'mean')
).sort_values('Revenue', ascending=False)

products['Revenue_Pct'] = (
    products['Revenue'] / 
    products['Revenue'].sum() * 100
).round(2)

products['Cumulative_Pct'] = (
    products['Revenue_Pct'].cumsum()
).round(2)

print("\nTop 5 Products:")
print(products.head(5)[
    ['Revenue','Orders','Revenue_Pct','Cumulative_Pct']
].to_string())

print("\nBottom 5 Products:")
print(products.tail(5)[
    ['Revenue','Orders','Revenue_Pct']
].to_string())

# Pareto check
pareto = products[
    products['Cumulative_Pct'] <= 80
]
print(f"\n📊 Pareto: {len(pareto)} products = "
      f"80% of revenue")

# ── SECTION 4: Gender Analysis ──────────────────
print("\n👥 CUSTOMER GENDER ANALYSIS")
print("-" * 40)

gender = df.groupby('Gender_Clean').agg(
    Revenue    = ('Amount',          'sum'),
    Orders     = ('TX ID',           'count'),
    Quantity   = ('Quantity',        'sum'),
    Avg_Rating = ('Rating C',        'mean'),
    Avg_Del    = ('Days to Deliver', 'mean')
).sort_values('Revenue', ascending=False)

gender['Revenue_Share'] = (
    gender['Revenue'] / 
    gender['Revenue'].sum() * 100
).round(2)

print(gender.round(2).to_string())

# ── SECTION 5: Channel Analysis ─────────────────
print("\n📱 SALES CHANNEL ANALYSIS")
print("-" * 40)

channels = df.groupby('Order Mode').agg(
    Revenue = ('Amount', 'sum'),
    Orders  = ('TX ID',  'count'),
    AOV     = ('Amount', 'mean')
).sort_values('Revenue', ascending=False)

channels['Revenue_Share'] = (
    channels['Revenue'] /
    channels['Revenue'].sum() * 100
).round(2)

print(channels.round(2).to_string())

# ── SECTION 6: County Analysis ──────────────────
print("\n🗺️  TOP 10 COUNTIES")
print("-" * 40)

counties = df.groupby('County').agg(
    Revenue    = ('Amount',          'sum'),
    Orders     = ('TX ID',           'count'),
    Avg_Del    = ('Days to Deliver', 'mean'),
    Avg_Rating = ('Rating C',        'mean')
).sort_values('Revenue', ascending=False).head(10)

counties['Rev_Share'] = (
    counties['Revenue'] /
    counties['Revenue'].sum() * 100
).round(2)

print(counties.round(2).to_string())

# ── SECTION 7: Delivery Analysis ────────────────
print("\n🚚 DELIVERY ANALYSIS")
print("-" * 40)

delivery = df.groupby('Days to Deliver').agg(
    Orders     = ('TX ID',   'count'),
    Avg_Rating = ('Rating C','mean')
).reset_index()

print(delivery.round(2).to_string(index=False))

corr = df['Days to Deliver'].corr(df['Rating C'])
print(f"\nCorrelation (Delivery vs Rating): {corr:.4f}")

# Save EDA report
print("\n💾 Saving EDA Report...")
with pd.ExcelWriter(
    'outputs/reports/eda_report.xlsx',
    engine='openpyxl'
) as writer:
    monthly.to_excel(
        writer, sheet_name='Monthly Analysis')
    products.to_excel(
        writer, sheet_name='Product Analysis')
    gender.to_excel(
        writer, sheet_name='Gender Analysis')
    channels.to_excel(
        writer, sheet_name='Channel Analysis')
    counties.to_excel(
        writer, sheet_name='County Analysis')
    delivery.to_excel(
        writer, sheet_name='Delivery Analysis')

print("✅ EDA Report saved!")
print("\n" + "=" * 50)
print("   EDA COMPLETE!")
print("=" * 50)