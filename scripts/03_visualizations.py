# ================================================
# FILE 3: VISUALIZATIONS
# Project: E-Commerce Sales Analysis
# ================================================

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import seaborn as sns
import warnings
warnings.filterwarnings('ignore')

print("=" * 50)
print("   CREATING VISUALIZATIONS")
print("=" * 50)

# Load data
df = pd.read_excel(
    'outputs/reports/cleaned_data_python.xlsx'
)

# ── COLOR PALETTE ────────────────────────────────
BLUE   = '#3B82F6'
TEAL   = '#06B6D4'
GREEN  = '#10B981'
AMBER  = '#F59E0B'
RED    = '#EF4444'
PURPLE = '#A855F7'
ORANGE = '#FB923C'
PINK   = '#EC4899'
DARK   = '#1E293B'
GRAY   = '#94A3B8'
BG     = '#F8FAFC'

plt.rcParams['figure.facecolor']  = 'white'
plt.rcParams['axes.facecolor']    = BG
plt.rcParams['font.family']       = 'DejaVu Sans'
plt.rcParams['axes.spines.top']   = False
plt.rcParams['axes.spines.right'] = False

# ── CHART 1: Monthly Revenue ─────────────────────
print("\n📊 Creating Chart 1: Monthly Revenue...")

monthly = df.groupby('Month_Name')['Amount']\
            .sum().reindex(['Jan','Feb','Mar'])

fig, ax = plt.subplots(figsize=(9, 5))
fig.patch.set_facecolor('white')

bar_colors = [BLUE, GREEN, AMBER]
bars = ax.bar(
    monthly.index,
    monthly.values,
    color=bar_colors,
    width=0.45,
    edgecolor='white',
    linewidth=1.5
)

for bar, val in zip(bars, monthly.values):
    ax.text(
        bar.get_x() + bar.get_width() / 2,
        bar.get_height() + 1500,
        f'${val:,.0f}',
        ha='center', va='bottom',
        fontweight='bold', fontsize=11,
        color=DARK
    )

# Growth annotations
growths = [None, '+10.1%', '-5.2%']
growth_colors = [None, GREEN, RED]
for i, (g, gc) in enumerate(
        zip(growths, growth_colors)):
    if g:
        ax.text(
            i, monthly.values[i] / 2,
            g, ha='center', va='center',
            fontsize=12, fontweight='bold',
            color='white'
        )

ax.set_title(
    'Monthly Revenue — Q1 2025',
    fontsize=15, fontweight='bold',
    color=DARK, pad=15
)
ax.set_ylabel('Revenue ($)', fontsize=11,
              color=GRAY)
ax.yaxis.set_major_formatter(
    plt.FuncFormatter(
        lambda x, p: f'${x/1000:.0f}K'))
ax.tick_params(colors=GRAY)
ax.set_facecolor(BG)

plt.tight_layout()
plt.savefig(
    'outputs/charts/01_monthly_revenue.png',
    dpi=150, bbox_inches='tight'
)
plt.close()
print("   ✅ Chart 1 saved!")

# ── CHART 2: Weekly Revenue Area ─────────────────
print("📊 Creating Chart 2: Weekly Revenue...")

weekly = df.groupby('Week_Num')['Amount'].sum()

fig, ax = plt.subplots(figsize=(13, 5))

ax.fill_between(
    weekly.index, weekly.values,
    alpha=0.25, color=TEAL
)
ax.plot(
    weekly.index, weekly.values,
    color=TEAL, linewidth=2.5,
    marker='o', markersize=5,
    markerfacecolor='white',
    markeredgecolor=TEAL,
    markeredgewidth=2
)

# Highlight peaks
peak_wk  = weekly.idxmax()
peak_val = weekly.max()
ax.scatter(
    [peak_wk], [peak_val],
    color=RED, s=120, zorder=5
)
ax.annotate(
    f'Peak Week {peak_wk}\n${peak_val:,.0f}',
    xy=(peak_wk, peak_val),
    xytext=(peak_wk + 0.8, peak_val - 4000),
    fontsize=9, color=RED, fontweight='bold',
    arrowprops=dict(
        arrowstyle='->', color=RED,
        lw=1.5
    )
)

ax.set_title(
    'Weekly Revenue Trend — Q1 2025 (13 Weeks)',
    fontsize=15, fontweight='bold',
    color=DARK, pad=15
)
ax.set_xlabel(
    'Week Number', fontsize=11, color=GRAY)
ax.set_ylabel(
    'Revenue ($)', fontsize=11, color=GRAY)
ax.yaxis.set_major_formatter(
    plt.FuncFormatter(
        lambda x, p: f'${x/1000:.0f}K'))
ax.set_xticks(weekly.index)
ax.set_xticklabels(
    [f'Wk{w}' for w in weekly.index],
    rotation=45, ha='right'
)
ax.tick_params(colors=GRAY)

plt.tight_layout()
plt.savefig(
    'outputs/charts/02_weekly_revenue.png',
    dpi=150, bbox_inches='tight'
)
plt.close()
print("   ✅ Chart 2 saved!")

# ── CHART 3: Top 10 Products ─────────────────────
print("📊 Creating Chart 3: Top 10 Products...")

top10 = df.groupby('Product')['Amount']\
          .sum().sort_values(ascending=True)\
          .tail(10)

bar_clrs = [
    '#1D4ED8','#2563EB','#3B82F6',
    '#60A5FA','#93C5FD','#BAE6FD',
    '#7DD3FC','#38BDF8','#0EA5E9','#0284C7'
]

fig, ax = plt.subplots(figsize=(11, 6))

bars = ax.barh(
    range(len(top10)),
    top10.values,
    color=bar_clrs,
    edgecolor='white',
    linewidth=0.8,
    height=0.65
)

ax.set_yticks(range(len(top10)))
ax.set_yticklabels(top10.index, fontsize=10)

for i, (bar, val) in enumerate(
        zip(bars, top10.values)):
    ax.text(
        bar.get_width() + 800,
        bar.get_y() + bar.get_height() / 2,
        f'${val:,.0f}',
        va='center', fontsize=9,
        color=DARK, fontweight='bold'
    )

ax.set_title(
    'Top 10 Products by Revenue',
    fontsize=15, fontweight='bold',
    color=DARK, pad=15
)
ax.set_xlabel(
    'Revenue ($)', fontsize=11, color=GRAY)
ax.xaxis.set_major_formatter(
    plt.FuncFormatter(
        lambda x, p: f'${x/1000:.0f}K'))
ax.tick_params(colors=GRAY)

plt.tight_layout()
plt.savefig(
    'outputs/charts/03_top_products.png',
    dpi=150, bbox_inches='tight'
)
plt.close()
print("   ✅ Chart 3 saved!")

# ── CHART 4: Pareto Chart ────────────────────────
print("📊 Creating Chart 4: Pareto Chart...")

all_prods = df.groupby('Product')['Amount']\
              .sum().sort_values(ascending=False)
all_prods_pct = (
    all_prods / all_prods.sum() * 100
)
cum_pct = all_prods_pct.cumsum()

fig, ax1 = plt.subplots(figsize=(13, 6))
ax2 = ax1.twinx()

colors_p = [
    BLUE if c <= 80 else GRAY
    for c in cum_pct.values
]
ax1.bar(
    range(len(all_prods)),
    all_prods_pct.values,
    color=colors_p,
    edgecolor='white',
    linewidth=0.8
)
ax2.plot(
    range(len(all_prods)),
    cum_pct.values,
    color=RED, linewidth=2.5,
    marker='o', markersize=5,
    markerfacecolor='white',
    markeredgecolor=RED
)

# 80% reference line
ax2.axhline(
    y=80, color=RED, linestyle='--',
    alpha=0.5, linewidth=1.5,
    label='80% Line'
)
ax2.text(
    len(all_prods) - 1, 82,
    '80% Line', color=RED,
    fontsize=9, ha='right'
)

ax1.set_xticks(range(len(all_prods)))
ax1.set_xticklabels(
    all_prods.index,
    rotation=45, ha='right', fontsize=9
)
ax1.set_ylabel(
    'Revenue %', fontsize=11, color=DARK)
ax2.set_ylabel(
    'Cumulative %', fontsize=11, color=RED)
ax1.set_title(
    'Pareto Analysis — 80/20 Revenue Rule',
    fontsize=15, fontweight='bold',
    color=DARK, pad=15
)

blue_patch = mpatches.Patch(
    color=BLUE, label='Top 80% Revenue Products'
)
gray_patch = mpatches.Patch(
    color=GRAY, label='Tail Products'
)
ax1.legend(
    handles=[blue_patch, gray_patch],
    loc='upper right'
)

plt.tight_layout()
plt.savefig(
    'outputs/charts/04_pareto.png',
    dpi=150, bbox_inches='tight'
)
plt.close()
print("   ✅ Chart 4 saved!")

# ── CHART 5: Gender Donut ────────────────────────
print("📊 Creating Chart 5: Gender Revenue...")

gender = df.groupby('Gender_Clean')['Amount']\
           .sum().sort_values(ascending=False)

fig, ax = plt.subplots(figsize=(8, 6))

pie_colors = [PINK, BLUE, GRAY, PURPLE]
wedges, texts, autotexts = ax.pie(
    gender.values,
    labels=None,
    colors=pie_colors,
    autopct='%1.1f%%',
    pctdistance=0.75,
    startangle=90,
    wedgeprops=dict(
        width=0.52,
        edgecolor='white',
        linewidth=2.5
    )
)

for autotext in autotexts:
    autotext.set_fontsize(11)
    autotext.set_fontweight('bold')
    autotext.set_color('white')

# Center text
ax.text(
    0, 0.1, '$649K',
    ha='center', va='center',
    fontsize=16, fontweight='bold',
    color=DARK
)
ax.text(
    0, -0.15, 'Total Revenue',
    ha='center', va='center',
    fontsize=9, color=GRAY
)

# Legend
legend_labels = [
    f'{g}: ${v:,.0f}'
    for g, v in zip(gender.index, gender.values)
]
ax.legend(
    legend_labels,
    loc='lower center',
    bbox_to_anchor=(0.5, -0.12),
    ncol=2, fontsize=9
)

ax.set_title(
    'Revenue Share by Gender Segment',
    fontsize=15, fontweight='bold',
    color=DARK, pad=15
)

plt.tight_layout()
plt.savefig(
    'outputs/charts/05_gender_revenue.png',
    dpi=150, bbox_inches='tight'
)
plt.close()
print("   ✅ Chart 5 saved!")

# ── CHART 6: Channel Bar ─────────────────────────
print("📊 Creating Chart 6: Channel Revenue...")

channels = df.groupby('Order Mode').agg(
    Revenue=('Amount', 'sum'),
    AOV=('Amount', 'mean')
).sort_values('Revenue', ascending=True)

ch_colors = [ORANGE, PURPLE, GREEN, TEAL, BLUE]

fig, ax = plt.subplots(figsize=(10, 5))
bars = ax.barh(
    channels.index,
    channels['Revenue'].values,
    color=ch_colors,
    edgecolor='white',
    linewidth=1,
    height=0.55
)

for bar, val in zip(bars, channels['Revenue']):
    ax.text(
        bar.get_width() + 1000,
        bar.get_y() + bar.get_height() / 2,
        f'${val:,.0f}',
        va='center', fontsize=10,
        color=DARK, fontweight='bold'
    )

ax.set_title(
    'Revenue by Sales Channel',
    fontsize=15, fontweight='bold',
    color=DARK, pad=15
)
ax.set_xlabel(
    'Revenue ($)', fontsize=11, color=GRAY)
ax.xaxis.set_major_formatter(
    plt.FuncFormatter(
        lambda x, p: f'${x/1000:.0f}K'))
ax.tick_params(colors=GRAY)

plt.tight_layout()
plt.savefig(
    'outputs/charts/06_channel_revenue.png',
    dpi=150, bbox_inches='tight'
)
plt.close()
print("   ✅ Chart 6 saved!")

# ── CHART 7: County Revenue ──────────────────────
print("📊 Creating Chart 7: County Revenue...")

top_county = df.groupby('County')['Amount']\
               .sum().sort_values(ascending=True)\
               .tail(10)

county_colors = [
    '#DBEAFE','#BFDBFE','#93C5FD',
    '#60A5FA','#3B82F6','#2563EB',
    '#1D4ED8','#1E40AF','#1E3A8A','#172554'
]

fig, ax = plt.subplots(figsize=(11, 6))
bars = ax.barh(
    range(len(top_county)),
    top_county.values,
    color=county_colors,
    edgecolor='white',
    linewidth=0.8,
    height=0.65
)

ax.set_yticks(range(len(top_county)))
ax.set_yticklabels(top_county.index, fontsize=10)

for bar, val in zip(bars, top_county.values):
    ax.text(
        bar.get_width() + 500,
        bar.get_y() + bar.get_height() / 2,
        f'${val:,.0f}',
        va='center', fontsize=9,
        color=DARK, fontweight='bold'
    )

ax.set_title(
    'Top 10 Counties by Revenue — California',
    fontsize=15, fontweight='bold',
    color=DARK, pad=15
)
ax.set_xlabel(
    'Revenue ($)', fontsize=11, color=GRAY)
ax.xaxis.set_major_formatter(
    plt.FuncFormatter(
        lambda x, p: f'${x/1000:.0f}K'))
ax.tick_params(colors=GRAY)

plt.tight_layout()
plt.savefig(
    'outputs/charts/07_county_revenue.png',
    dpi=150, bbox_inches='tight'
)
plt.close()
print("   ✅ Chart 7 saved!")

# ── CHART 8: Delivery vs Rating Scatter ──────────
print("📊 Creating Chart 8: Delivery vs Rating...")

del_rat = df.groupby('Days to Deliver').agg(
    AvgRating=('Rating C',  'mean'),
    Orders   =('TX ID',     'count')
).reset_index()

fig, ax = plt.subplots(figsize=(10, 5))

scatter = ax.scatter(
    del_rat['Days to Deliver'],
    del_rat['AvgRating'],
    s=del_rat['Orders'] * 0.6,
    c=del_rat['Days to Deliver'],
    cmap='RdYlGn_r',
    alpha=0.85,
    edgecolors='white',
    linewidth=0.8,
    zorder=3
)

z = np.polyfit(
    del_rat['Days to Deliver'],
    del_rat['AvgRating'], 1
)
p_fn = np.poly1d(z)
x_ln = np.linspace(0, 14, 100)
ax.plot(
    x_ln, p_fn(x_ln),
    '--', color=RED,
    alpha=0.7, linewidth=1.8,
    label=f'Trend (slope={z[0]:.4f})'
)

plt.colorbar(scatter, ax=ax,
             label='Days to Deliver')
ax.set_title(
    'Delivery Days vs Customer Rating',
    fontsize=15, fontweight='bold',
    color=DARK, pad=15
)
ax.set_xlabel(
    'Days to Deliver', fontsize=11, color=GRAY)
ax.set_ylabel(
    'Avg Customer Rating', fontsize=11,
    color=GRAY)
ax.set_ylim(3.0, 5.0)
ax.legend(fontsize=9)
ax.tick_params(colors=GRAY)

plt.tight_layout()
plt.savefig(
    'outputs/charts/08_delivery_rating.png',
    dpi=150, bbox_inches='tight'
)
plt.close()
print("   ✅ Chart 8 saved!")

# ── CHART 9: KPI Summary Visual ──────────────────
print("📊 Creating Chart 9: KPI Summary...")

kpis = {
    'Total\nRevenue':    ('$649,020', BLUE),
    'Total\nOrders':     ('2,400',    TEAL),
    'Total\nQuantity':   ('11,997',   GREEN),
    'Avg Order\nValue':  ('$270.42',  AMBER),
    'Avg\nRating':       ('3.96/5',   PURPLE),
    'Avg\nDelivery':     ('2.34d',    ORANGE),
}

fig, axes = plt.subplots(1, 6, figsize=(16, 3))
fig.patch.set_facecolor('#0F1923')

for ax, (label, (val, color)) in zip(
        axes, kpis.items()):
    ax.set_facecolor('#162032')
    ax.text(
        0.5, 0.65, val,
        transform=ax.transAxes,
        ha='center', va='center',
        fontsize=14, fontweight='bold',
        color='white'
    )
    ax.text(
        0.5, 0.25, label,
        transform=ax.transAxes,
        ha='center', va='center',
        fontsize=9, color='#94A3B8'
    )
    for spine in ax.spines.values():
        spine.set_edgecolor(color)
        spine.set_linewidth(2.5)
    ax.set_xticks([])
    ax.set_yticks([])

fig.suptitle(
    'E-Commerce KPI Summary — Q1 2025',
    fontsize=14, fontweight='bold',
    color='white', y=1.02
)

plt.tight_layout()
plt.savefig(
    'outputs/charts/09_kpi_summary.png',
    dpi=150, bbox_inches='tight',
    facecolor='#0F1923'
)
plt.close()
print("   ✅ Chart 9 saved!")

print("\n" + "=" * 50)
print(f"   ALL 9 CHARTS SAVED!")
print("   Location: outputs/charts/")
print("=" * 50)