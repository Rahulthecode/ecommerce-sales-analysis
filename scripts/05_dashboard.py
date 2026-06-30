# ==========================================================
# FILE : 05_dashboard.py
# PART 1 / 4
# Professional Dashboard Generator
# ==========================================================

import os
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from matplotlib.gridspec import GridSpec
from matplotlib.patches import FancyBboxPatch

print("="*60)
print("CREATING PROFESSIONAL DASHBOARD")
print("="*60)

# ----------------------------------------------------------
# Paths
# ----------------------------------------------------------

DATA_FILE = "outputs/reports/cleaned_data_python.xlsx"

OUTPUT_FOLDER = "outputs/dashboard"

os.makedirs(OUTPUT_FOLDER,exist_ok=True)

OUTPUT_FILE = os.path.join(
    OUTPUT_FOLDER,
    "Ecommerce_Dashboard.png"
)

# ----------------------------------------------------------
# Load Data
# ----------------------------------------------------------

df = pd.read_excel(DATA_FILE)

# ----------------------------------------------------------
# KPIs
# ----------------------------------------------------------

total_revenue = df["Amount"].sum()

total_orders = len(df)

total_quantity = df["Quantity"].sum()

avg_order = df["Amount"].mean()

avg_rating = df["Rating C"].mean()

avg_delivery = df["Days to Deliver"].mean()

# ----------------------------------------------------------
# Monthly
# ----------------------------------------------------------

monthly = (
    df.groupby("Month_Name")["Amount"]
      .sum()
)

month_order = [
    "Jan",
    "Feb",
    "Mar",
    "Apr",
    "May",
    "Jun",
    "Jul",
    "Aug",
    "Sep",
    "Oct",
    "Nov",
    "Dec"
]

monthly = monthly.reindex(month_order).dropna()

# ----------------------------------------------------------
# Weekly
# ----------------------------------------------------------

weekly = (
    df.groupby("Week_Num")["Amount"]
      .sum()
)

# ----------------------------------------------------------
# Product
# ----------------------------------------------------------

top_products = (
    df.groupby("Product")["Amount"]
      .sum()
      .sort_values()
      .tail(10)
)

# ----------------------------------------------------------
# Gender
# ----------------------------------------------------------

gender = (
    df.groupby("Gender_Clean")["Amount"]
      .sum()
)

# ----------------------------------------------------------
# County
# ----------------------------------------------------------

county = (
    df.groupby("County")["Amount"]
      .sum()
      .sort_values()
      .tail(10)
)

# ----------------------------------------------------------
# Channel
# ----------------------------------------------------------

channel = (
    df.groupby("Order Mode")["Amount"]
      .sum()
)

# ----------------------------------------------------------
# Delivery
# ----------------------------------------------------------

delivery = (
    df.groupby("Days to Deliver")
      .agg(
          Rating=("Rating C","mean"),
          Orders=("TX ID","count")
      )
      .reset_index()
)

# ----------------------------------------------------------
# Dashboard Figure
# ----------------------------------------------------------

fig = plt.figure(
    figsize=(20,14),
    facecolor="#EEF3F8"
)

gs = GridSpec(
    16,
    12,
    figure=fig,
    hspace=1.0,
    wspace=0.8
)

# ----------------------------------------------------------
# Title
# ----------------------------------------------------------

title = fig.add_subplot(gs[0:1,:])

title.axis("off")

title.text(
    0.5,
    0.5,
    "E-Commerce Sales Dashboard",
    fontsize=24,
    fontweight="bold",
    ha="center",
    color="#0F172A"
)

subtitle = fig.add_subplot(gs[1:2,:])

subtitle.axis("off")

subtitle.text(
    0.5,
    0.5,
    "Excel + Python Portfolio Project",
    fontsize=12,
    ha="center",
    color="#475569"
)

print("Part 1 Loaded...")

# ==========================================================
# KPI CARDS
# ==========================================================

def kpi_card(position, title, value, color):

    ax = fig.add_subplot(position)

    ax.set_xticks([])
    ax.set_yticks([])

    ax.set_facecolor("white")

    for spine in ax.spines.values():
        spine.set_visible(False)

    card = FancyBboxPatch(
        (0.02,0.05),
        0.96,
        0.90,
        boxstyle="round,pad=0.02",
        linewidth=2,
        edgecolor=color,
        facecolor="white"
    )

    ax.add_patch(card)

    ax.text(
        0.5,
        0.68,
        value,
        ha="center",
        fontsize=18,
        fontweight="bold",
        color="#111827"
    )

    ax.text(
        0.5,
        0.28,
        title,
        ha="center",
        fontsize=10,
        color="#64748B"
    )

# ==========================================================
# KPI ROW
# ==========================================================

kpi_card(
    gs[2:4,0:2],
    "Revenue",
    f"${total_revenue:,.0f}",
    "#2563EB"
)

kpi_card(
    gs[2:4,2:4],
    "Orders",
    f"{total_orders:,}",
    "#10B981"
)

kpi_card(
    gs[2:4,4:6],
    "Quantity",
    f"{total_quantity:,}",
    "#F59E0B"
)

kpi_card(
    gs[2:4,6:8],
    "Avg Order",
    f"${avg_order:.2f}",
    "#EC4899"
)

kpi_card(
    gs[2:4,8:10],
    "Rating",
    f"{avg_rating:.2f}",
    "#8B5CF6"
)

kpi_card(
    gs[2:4,10:12],
    "Delivery",
    f"{avg_delivery:.2f} d",
    "#14B8A6"
)

# ==========================================================
# Monthly Revenue
# ==========================================================

ax1 = fig.add_subplot(gs[4:9,0:6])

ax1.set_facecolor("white")

ax1.plot(
    monthly.index,
    monthly.values,
    linewidth=3,
    marker="o",
    color="#2563EB"
)

ax1.fill_between(
    monthly.index,
    monthly.values,
    color="#DBEAFE",
    alpha=.6
)

ax1.set_title(
    "Monthly Revenue Trend",
    fontsize=14,
    fontweight="bold"
)

ax1.grid(alpha=.25)

ax1.tick_params(labelsize=9)

# ==========================================================
# Weekly Revenue
# ==========================================================

ax2 = fig.add_subplot(gs[4:9,6:12])

ax2.set_facecolor("white")

ax2.fill_between(
    weekly.index,
    weekly.values,
    alpha=.35,
    color="#10B981"
)

ax2.plot(
    weekly.index,
    weekly.values,
    linewidth=2.5,
    color="#059669"
)

ax2.scatter(
    weekly.index,
    weekly.values,
    s=25,
    color="#065F46"
)

ax2.set_title(
    "Weekly Revenue Trend",
    fontsize=14,
    fontweight="bold"
)

ax2.grid(alpha=.25)

ax2.tick_params(labelsize=8)

print("Part 2 Loaded...")

# ==========================================================
# TOP PRODUCTS
# ==========================================================

ax3 = fig.add_subplot(gs[9:13,0:4])

ax3.set_facecolor("white")

bars = ax3.barh(
    top_products.index,
    top_products.values,
    color="#2563EB"
)

ax3.set_title(
    "Top Products",
    fontsize=14,
    fontweight="bold"
)

ax3.grid(axis="x",alpha=.25)

for bar in bars:

    w = bar.get_width()

    ax3.text(
        w + 500,
        bar.get_y()+bar.get_height()/2,
        f"${w:,.0f}",
        va="center",
        fontsize=8
    )

# ==========================================================
# COUNTY
# ==========================================================

ax4 = fig.add_subplot(gs[9:13,4:8])

ax4.set_facecolor("white")

bars = ax4.barh(
    county.index,
    county.values,
    color="#0EA5E9"
)

ax4.set_title(
    "Top Counties",
    fontsize=14,
    fontweight="bold"
)

ax4.grid(axis="x",alpha=.25)

for bar in bars:

    w = bar.get_width()

    ax4.text(
        w + 300,
        bar.get_y()+bar.get_height()/2,
        f"${w:,.0f}",
        fontsize=8,
        va="center"
    )

# ==========================================================
# GENDER DONUT
# ==========================================================

ax5 = fig.add_subplot(gs[9:13,8:12])

colors_gender = [
    "#3B82F6",
    "#EC4899",
    "#A855F7",
    "#94A3B8"
]

wedges,texts,autotexts = ax5.pie(

    gender.values,

    labels=gender.index,

    startangle=90,

    autopct="%1.1f%%",

    colors=colors_gender[:len(gender)],

    wedgeprops=dict(
        width=.45,
        edgecolor="white"
    )
)

ax5.text(
    0,
    0,
    "Revenue",
    ha="center",
    fontsize=11,
    fontweight="bold"
)

ax5.set_title(
    "Revenue by Gender",
    fontsize=14,
    fontweight="bold"
)

# ==========================================================
# SALES CHANNEL
# ==========================================================

ax6 = fig.add_subplot(gs[13:16,0:6])

bars = ax6.bar(

    channel.index,

    channel.values,

    color=[
        "#2563EB",
        "#10B981",
        "#F59E0B",
        "#EF4444",
        "#8B5CF6"
    ][:len(channel)]

)

ax6.set_facecolor("white")

ax6.set_title(
    "Revenue by Order Mode",
    fontsize=14,
    fontweight="bold"
)

ax6.grid(axis="y",alpha=.25)

for bar in bars:

    h = bar.get_height()

    ax6.text(

        bar.get_x()+bar.get_width()/2,

        h+500,

        f"${h:,.0f}",

        ha="center",

        fontsize=8

    )

print("Part 3 Loaded...")

# ==========================================================
# DELIVERY vs RATING
# ==========================================================

ax7 = fig.add_subplot(gs[13:16,6:12])

ax7.set_facecolor("white")

scatter = ax7.scatter(

    delivery["Days to Deliver"],

    delivery["Rating"],

    s=delivery["Orders"] * 2,

    c=delivery["Days to Deliver"],

    cmap="viridis",

    alpha=0.75,

    edgecolors="black",

    linewidths=0.4

)

ax7.set_title(

    "Delivery Days vs Customer Rating",

    fontsize=14,

    fontweight="bold"

)

ax7.set_xlabel("Days to Deliver")

ax7.set_ylabel("Average Rating")

ax7.grid(alpha=.25)

# Trend Line

z = np.polyfit(

    delivery["Days to Deliver"],

    delivery["Rating"],

    1

)

p = np.poly1d(z)

x = np.linspace(

    delivery["Days to Deliver"].min(),

    delivery["Days to Deliver"].max(),

    100

)

ax7.plot(

    x,

    p(x),

    color="red",

    linewidth=2,

    linestyle="--",

    label="Trend"

)

ax7.legend()

plt.colorbar(

    scatter,

    ax=ax7,

    label="Delivery Days"

)

# ==========================================================
# FOOTER
# ==========================================================

fig.text(

    0.5,

    0.015,

    "Created using Python • Pandas • Matplotlib | Rahul Jangra",

    ha="center",

    fontsize=11,

    color="#64748B"

)

# ==========================================================
# SAVE DASHBOARD
# ==========================================================

plt.tight_layout()

plt.savefig(

    OUTPUT_FILE,

    dpi=300,

    bbox_inches="tight"

)

plt.close()

print("=" * 60)

print("✅ PROFESSIONAL DASHBOARD CREATED SUCCESSFULLY!")

print("=" * 60)

print()

print(f"Dashboard saved at : {OUTPUT_FILE}")

print()

print("Open this file to view your dashboard.")

print("=" * 60)