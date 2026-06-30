# ==========================================================
# 04_generate_report.py
# PART 1 / 4
# Professional PDF Report Generator
# ==========================================================

import os
from datetime import datetime

import pandas as pd

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Image,
    Table,
    TableStyle,
    PageBreak,
)

print("=" * 60)
print("GENERATING PROFESSIONAL PDF REPORT")
print("=" * 60)

# ----------------------------------------------------------
# Paths
# ----------------------------------------------------------

DATA_FILE = "outputs/reports/cleaned_data_python.xlsx"
CHART_FOLDER = "outputs/charts"
OUTPUT_FOLDER = "outputs/pdf"

os.makedirs(OUTPUT_FOLDER, exist_ok=True)

PDF_FILE = os.path.join(
    OUTPUT_FOLDER,
    "Ecommerce_Executive_Report.pdf"
)

# ----------------------------------------------------------
# Load Data
# ----------------------------------------------------------

print("Loading cleaned data...")

df = pd.read_excel(DATA_FILE)

print("Rows :", len(df))
print("Columns :", len(df.columns))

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
# Styles
# ----------------------------------------------------------

styles = getSampleStyleSheet()

title_style = styles["Heading1"]
title_style.alignment = TA_CENTER
title_style.textColor = colors.HexColor("#1E3A8A")

heading_style = styles["Heading2"]
heading_style.textColor = colors.HexColor("#2563EB")

normal_style = styles["BodyText"]

# ----------------------------------------------------------
# PDF
# ----------------------------------------------------------

doc = SimpleDocTemplate(
    PDF_FILE,
    rightMargin=25,
    leftMargin=25,
    topMargin=25,
    bottomMargin=25,
)

story = []

# ----------------------------------------------------------
# Cover Page
# ----------------------------------------------------------

story.append(
    Paragraph(
        "E-Commerce Sales Analytics Report",
        title_style,
    )
)

story.append(Spacer(1, 0.35 * inch))

story.append(
    Paragraph(
        "<b>Portfolio Project</b>",
        heading_style,
    )
)

story.append(Spacer(1, 0.15 * inch))

story.append(
    Paragraph(
        "Prepared using Excel + Python",
        normal_style,
    )
)

story.append(
    Paragraph(
        datetime.now().strftime("%d %B %Y"),
        normal_style,
    )
)

story.append(PageBreak())

# ----------------------------------------------------------
# Executive Summary
# ----------------------------------------------------------

story.append(
    Paragraph(
        "Executive Summary",
        heading_style,
    )
)

summary = f"""
This report analyzes 2,400 e-commerce transactions.

Total Revenue :
<b>${total_revenue:,.2f}</b>

Average Order Value :
<b>${avg_order:,.2f}</b>

Average Rating :
<b>{avg_rating:.2f}</b>

Average Delivery :
<b>{avg_delivery:.2f} days</b>

The report contains automated insights generated
using Python.
"""

story.append(
    Paragraph(summary, normal_style)
)

story.append(Spacer(1, 0.25 * inch))

# ----------------------------------------------------------
# KPI Table
# ----------------------------------------------------------

table_data = [
    ["Metric", "Value"],
    ["Revenue", f"${total_revenue:,.2f}"],
    ["Orders", f"{total_orders:,}"],
    ["Quantity", f"{total_quantity:,}"],
    ["Average Order Value", f"${avg_order:,.2f}"],
    ["Average Rating", f"{avg_rating:.2f}"],
    ["Average Delivery", f"{avg_delivery:.2f} Days"],
]

table = Table(table_data, colWidths=[240, 180])

table.setStyle(
    TableStyle(
        [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2563EB")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
            ("BACKGROUND", (0, 1), (-1, -1), colors.whitesmoke),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("BOTTOMPADDING", (0, 0), (-1, 0), 10),
        ]
    )
)

story.append(table)

story.append(PageBreak())

print("Part 1 Loaded...")

# ----------------------------------------------------------
# Monthly Revenue Chart
# ----------------------------------------------------------

story.append(
    Paragraph(
        "1. Monthly Revenue Trend",
        heading_style,
    )
)

chart = os.path.join(
    CHART_FOLDER,
    "01_monthly_revenue.png"
)

if os.path.exists(chart):
    story.append(
        Image(
            chart,
            width=6.6*inch,
            height=3.8*inch
        )
    )

monthly = (
    df.groupby("Month_Name")["Amount"]
      .sum()
      .sort_values(ascending=False)
)

best_month = monthly.idxmax()
best_value = monthly.max()

story.append(
    Paragraph(
        f"""
<b>Insight</b><br/>

Highest revenue was generated in
<b>{best_month}</b> with revenue of
<b>${best_value:,.2f}</b>.

This indicates the strongest sales
performance during the analyzed period.
""",
        normal_style
    )
)

story.append(Spacer(1,0.25*inch))

# ----------------------------------------------------------
# Weekly Revenue
# ----------------------------------------------------------

story.append(
    Paragraph(
        "2. Weekly Revenue Trend",
        heading_style
    )
)

chart = os.path.join(
    CHART_FOLDER,
    "02_weekly_revenue.png"
)

if os.path.exists(chart):
    story.append(
        Image(
            chart,
            width=6.6*inch,
            height=3.8*inch
        )
    )

weekly = (
    df.groupby("Week_Num")["Amount"]
      .sum()
)

peak_week = weekly.idxmax()

story.append(
    Paragraph(
        f"""
<b>Insight</b><br/>

Week <b>{peak_week}</b>
generated the highest revenue.

Weekly trend suggests
stable business growth with
minor seasonal fluctuations.
""",
        normal_style
    )
)

story.append(PageBreak())

# ----------------------------------------------------------
# Product Revenue
# ----------------------------------------------------------

story.append(
    Paragraph(
        "3. Top Products",
        heading_style
    )
)

chart = os.path.join(
    CHART_FOLDER,
    "03_top_products.png"
)

if os.path.exists(chart):
    story.append(
        Image(
            chart,
            width=6.5*inch,
            height=4.2*inch
        )
    )

products = (
    df.groupby("Product")["Amount"]
      .sum()
      .sort_values(
          ascending=False
      )
)

top_product = products.index[0]
top_product_rev = products.iloc[0]

story.append(
    Paragraph(
        f"""
<b>Insight</b><br/>

Top selling product:

<b>{top_product}</b>

Revenue:

<b>${top_product_rev:,.2f}</b>

This product contributes
significantly towards total sales.
""",
        normal_style
    )
)

story.append(Spacer(1,0.20*inch))

# ----------------------------------------------------------
# Pareto
# ----------------------------------------------------------

story.append(
    Paragraph(
        "4. Pareto Analysis",
        heading_style
    )
)

chart = os.path.join(
    CHART_FOLDER,
    "04_pareto.png"
)

if os.path.exists(chart):
    story.append(
        Image(
            chart,
            width=6.6*inch,
            height=4*inch
        )
    )

story.append(
    Paragraph(
"""
<b>Business Insight</b>

A limited number of products
generate the majority of revenue.

Management should prioritize
inventory and promotions
for these products.
""",
normal_style
)
)

story.append(PageBreak())

print("Part 2 Loaded...")

# ----------------------------------------------------------
# Gender Analysis
# ----------------------------------------------------------

story.append(
    Paragraph(
        "5. Customer Gender Analysis",
        heading_style
    )
)

chart = os.path.join(
    CHART_FOLDER,
    "05_gender_revenue.png"
)

if os.path.exists(chart):
    story.append(
        Image(
            chart,
            width=6.2*inch,
            height=4*inch
        )
    )

gender = (
    df.groupby("Gender_Clean")["Amount"]
      .sum()
      .sort_values(ascending=False)
)

best_gender = gender.idxmax()
best_gender_rev = gender.max()

story.append(
    Paragraph(
        f"""
<b>Insight</b><br/>

Highest revenue was generated by

<b>{best_gender}</b>

Revenue

<b>${best_gender_rev:,.2f}</b>

Marketing campaigns can be
optimized around this customer segment.
""",
        normal_style
    )
)

story.append(Spacer(1,0.20*inch))

# ----------------------------------------------------------
# Sales Channel
# ----------------------------------------------------------

story.append(
    Paragraph(
        "6. Order Mode Analysis",
        heading_style
    )
)

chart = os.path.join(
    CHART_FOLDER,
    "06_channel_revenue.png"
)

if os.path.exists(chart):
    story.append(
        Image(
            chart,
            width=6.4*inch,
            height=3.8*inch
        )
    )

channel = (
    df.groupby("Order Mode")["Amount"]
      .sum()
      .sort_values(ascending=False)
)

top_channel = channel.idxmax()

story.append(
    Paragraph(
        f"""
<b>Insight</b>

Highest performing sales channel

<b>{top_channel}</b>

Business should continue
investing in this channel
to maximize revenue.
""",
        normal_style
    )
)

story.append(PageBreak())

# ----------------------------------------------------------
# County Analysis
# ----------------------------------------------------------

story.append(
    Paragraph(
        "7. County Performance",
        heading_style
    )
)

chart = os.path.join(
    CHART_FOLDER,
    "07_county_revenue.png"
)

if os.path.exists(chart):
    story.append(
        Image(
            chart,
            width=6.5*inch,
            height=4.2*inch
        )
    )

county = (
    df.groupby("County")["Amount"]
      .sum()
      .sort_values(ascending=False)
)

best_county = county.idxmax()
best_county_rev = county.max()

story.append(
    Paragraph(
        f"""
<b>Insight</b>

Top county

<b>{best_county}</b>

Revenue

<b>${best_county_rev:,.2f}</b>

This region has the
highest contribution
towards total sales.
""",
        normal_style
    )
)

story.append(Spacer(1,0.20*inch))

# ----------------------------------------------------------
# Delivery Analysis
# ----------------------------------------------------------

story.append(
    Paragraph(
        "8. Delivery Performance",
        heading_style
    )
)

chart = os.path.join(
    CHART_FOLDER,
    "08_delivery_rating.png"
)

if os.path.exists(chart):
    story.append(
        Image(
            chart,
            width=6.3*inch,
            height=4.1*inch
        )
    )

corr = df["Days to Deliver"].corr(
    df["Rating C"]
)

story.append(
    Paragraph(
        f"""
<b>Correlation</b>

Delivery vs Rating

<b>{corr:.3f}</b>

The relationship between
delivery speed and customer
rating is relatively weak.

Further operational analysis
is recommended.
""",
        normal_style
    )
)

story.append(PageBreak())

# ----------------------------------------------------------
# Recommendations
# ----------------------------------------------------------

story.append(
    Paragraph(
        "Business Recommendations",
        heading_style
    )
)

recommendations = [
"Increase inventory for top-performing products.",
"Focus marketing campaigns on high-value customer segments.",
"Improve logistics in low-performing counties.",
"Continue investing in the highest revenue sales channel.",
"Monitor delivery delays greater than 7 days.",
"Track KPIs monthly using the Excel dashboard.",
"Use Python automation for future reporting.",
"Build Power BI dashboard for executive reporting."
]

for i, rec in enumerate(recommendations,1):
    story.append(
        Paragraph(
            f"{i}. {rec}",
            normal_style
        )
    )

story.append(PageBreak())

print("Part 3 Loaded...")

# ----------------------------------------------------------
# Final KPI Summary
# ----------------------------------------------------------

story.append(
    Paragraph(
        "Final KPI Summary",
        heading_style
    )
)

kpi_data = [
    ["Metric", "Result"],
    ["Total Revenue", f"${total_revenue:,.2f}"],
    ["Total Orders", f"{total_orders:,}"],
    ["Total Quantity", f"{total_quantity:,}"],
    ["Average Order Value", f"${avg_order:,.2f}"],
    ["Average Rating", f"{avg_rating:.2f} / 5"],
    ["Average Delivery", f"{avg_delivery:.2f} Days"],
]

kpi_table = Table(
    kpi_data,
    colWidths=[250,180]
)

kpi_table.setStyle(
    TableStyle([
        ("BACKGROUND",(0,0),(-1,0),colors.HexColor("#1E40AF")),
        ("TEXTCOLOR",(0,0),(-1,0),colors.white),
        ("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),
        ("BACKGROUND",(0,1),(-1,-1),colors.whitesmoke),
        ("GRID",(0,0),(-1,-1),0.5,colors.grey),
        ("ALIGN",(0,0),(-1,-1),"CENTER"),
        ("BOTTOMPADDING",(0,0),(-1,0),10),
    ])
)

story.append(kpi_table)

story.append(Spacer(1,0.35*inch))

# ----------------------------------------------------------
# Overall Conclusion
# ----------------------------------------------------------

story.append(
    Paragraph(
        "Overall Conclusion",
        heading_style
    )
)

conclusion = f"""
This report analyzed
<b>{total_orders:,}</b> customer orders
with a total revenue of

<b>${total_revenue:,.2f}</b>.

Python was used for

• Data Cleaning

• Exploratory Data Analysis

• Automated Visualizations

• KPI Reporting

• Business Insights

• PDF Report Automation

The workflow demonstrates an
end-to-end Data Analytics project
using Excel and Python.

This project is suitable for
portfolio, GitHub,
resume and interview demonstrations.
"""

story.append(
    Paragraph(
        conclusion,
        normal_style
    )
)

story.append(Spacer(1,0.30*inch))

story.append(
    Paragraph(
        "<b>Prepared by:</b> Rahul Jangra",
        normal_style
    )
)

story.append(
    Paragraph(
        "Data Analyst Portfolio Project",
        normal_style
    )
)

story.append(
    Paragraph(
        datetime.now().strftime("%d %B %Y"),
        normal_style
    )
)

# ----------------------------------------------------------
# Build PDF
# ----------------------------------------------------------

print("Creating PDF...")

doc.build(story)

print("="*60)
print("PDF REPORT GENERATED SUCCESSFULLY")
print("="*60)
print()
print("Location:")
print(PDF_FILE)
print()
print("DONE")
print("="*60)