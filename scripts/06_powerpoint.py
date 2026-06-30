# ==========================================================
# FILE : 06_powerpoint.py
# Automatic PowerPoint Generator
# ==========================================================

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
import os
import pandas as pd

print("="*60)
print("CREATING POWERPOINT PRESENTATION")
print("="*60)

# ----------------------------------------------------------
# Paths
# ----------------------------------------------------------

REPORT_FILE = "outputs/reports/cleaned_data_python.xlsx"

DASHBOARD = "outputs/dashboard/Ecommerce_Dashboard.png"

OUTPUT_FOLDER = "outputs/presentation"

os.makedirs(OUTPUT_FOLDER, exist_ok=True)

OUTPUT_FILE = os.path.join(
    OUTPUT_FOLDER,
    "Ecommerce_Analysis_Presentation.pptx"
)

# ----------------------------------------------------------
# Load Data
# ----------------------------------------------------------

df = pd.read_excel(REPORT_FILE)

total_revenue = df["Amount"].sum()
total_orders = len(df)
total_quantity = df["Quantity"].sum()
avg_order = df["Amount"].mean()
avg_rating = df["Rating C"].mean()
avg_delivery = df["Days to Deliver"].mean()

prs = Presentation()

prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

# ==========================================================
# Helper Function
# ==========================================================

def add_title(slide, text):

    title = slide.shapes.add_textbox(
        Inches(0.5),
        Inches(0.2),
        Inches(12),
        Inches(0.6)
    )

    p = title.text_frame.paragraphs[0]

    p.text = text

    p.font.size = Pt(26)

    p.font.bold = True

    p.alignment = PP_ALIGN.LEFT

# ==========================================================
# SLIDE 1
# ==========================================================

slide_layout = prs.slide_layouts[6]

slide = prs.slides.add_slide(slide_layout)

add_title(
    slide,
    "E-Commerce Sales Analysis Dashboard"
)

sub = slide.shapes.add_textbox(
    Inches(0.8),
    Inches(1.2),
    Inches(8),
    Inches(2)
)

p = sub.text_frame.paragraphs[0]

p.text = "Excel + Python Data Analytics Project"

p.font.size = Pt(22)

p.font.bold = True

p = sub.text_frame.add_paragraph()

p.text = "Prepared By : Rahul Jangra"

p.font.size = Pt(18)

p = sub.text_frame.add_paragraph()

p.text = "Tools Used : Excel | Python | Pandas | Matplotlib"

p.font.size = Pt(16)

print("Slide 1 Created")

# ==========================================================
# SLIDE 2 : EXECUTIVE DASHBOARD
# ==========================================================

slide = prs.slides.add_slide(prs.slide_layouts[6])

add_title(
    slide,
    "Executive Dashboard"
)

if os.path.exists(DASHBOARD):

    slide.shapes.add_picture(
        DASHBOARD,
        Inches(0.35),
        Inches(0.8),
        width=Inches(12.5)
    )

else:

    txt = slide.shapes.add_textbox(
        Inches(1),
        Inches(2),
        Inches(8),
        Inches(1)
    )

    p = txt.text_frame.paragraphs[0]

    p.text = "Dashboard image not found."

    p.font.size = Pt(22)

print("Slide 2 Created")

# ==========================================================
# SLIDE 3 : KPI SUMMARY
# ==========================================================

slide = prs.slides.add_slide(prs.slide_layouts[6])

add_title(
    slide,
    "Key Performance Indicators"
)

kpis = [

    ("Total Revenue",
     f"${total_revenue:,.2f}"),

    ("Total Orders",
     f"{total_orders:,}"),

    ("Total Quantity",
     f"{total_quantity:,}"),

    ("Average Order Value",
     f"${avg_order:,.2f}"),

    ("Average Rating",
     f"{avg_rating:.2f}/5"),

    ("Average Delivery",
     f"{avg_delivery:.2f} Days")

]

left = 0.7
top = 1.1

for i,(title,value) in enumerate(kpis):

    row = i//2

    col = i%2

    x = Inches(left + col*6)

    y = Inches(top + row*1.5)

    box = slide.shapes.add_textbox(
        x,
        y,
        Inches(5),
        Inches(1)
    )

    tf = box.text_frame

    p = tf.paragraphs[0]

    p.text = title

    p.font.bold = True

    p.font.size = Pt(20)

    p = tf.add_paragraph()

    p.text = value

    p.font.size = Pt(28)

print("Slide 3 Created")

# ==========================================================
# SLIDE 4 : BUSINESS INSIGHTS
# ==========================================================

slide = prs.slides.add_slide(prs.slide_layouts[6])

add_title(
    slide,
    "Key Business Insights"
)

insights = [

"• Total Revenue exceeded $649K from 2,400 customer orders.",

"• Average Order Value remained around $270 per transaction.",

"• Average customer rating is close to 4/5 indicating good satisfaction.",

"• Most deliveries were completed within 2–3 days.",

"• A small number of delayed deliveries (78) were identified as outliers.",

"• Revenue is concentrated among a few high-performing products.",

"• Certain counties consistently generate higher sales than others.",

"• Online order channels contribute the majority of revenue."

]

box = slide.shapes.add_textbox(
    Inches(0.7),
    Inches(1.0),
    Inches(12),
    Inches(5.5)
)

tf = box.text_frame

for i,item in enumerate(insights):

    if i==0:
        p=tf.paragraphs[0]
    else:
        p=tf.add_paragraph()

    p.text=item
    p.level=0
    p.font.size=Pt(20)

print("Slide 4 Created")

# ==========================================================
# SLIDE 5 : TOP PRODUCTS
# ==========================================================

slide = prs.slides.add_slide(prs.slide_layouts[6])

add_title(
    slide,
    "Top Revenue Products"
)

top_products = (
    df.groupby("Product")["Amount"]
      .sum()
      .sort_values(ascending=False)
      .head(10)
)

rows = len(top_products)+1
cols = 2

table = slide.shapes.add_table(
    rows,
    cols,
    Inches(0.8),
    Inches(1.0),
    Inches(7),
    Inches(4.8)
).table

table.cell(0,0).text="Product"
table.cell(0,1).text="Revenue"

for i,(prod,val) in enumerate(top_products.items(),start=1):

    table.cell(i,0).text=str(prod)
    table.cell(i,1).text=f"${val:,.2f}"

print("Slide 5 Created")

# ==========================================================
# SLIDE 6 : ORDER MODE
# ==========================================================

slide = prs.slides.add_slide(prs.slide_layouts[6])

add_title(
    slide,
    "Revenue by Order Mode"
)

order_mode = (
    df.groupby("Order Mode")["Amount"]
      .sum()
      .sort_values(ascending=False)
)

rows = len(order_mode)+1

table = slide.shapes.add_table(
    rows,
    2,
    Inches(1),
    Inches(1.1),
    Inches(6),
    Inches(4.5)
).table

table.cell(0,0).text="Order Mode"
table.cell(0,1).text="Revenue"

for i,(mode,val) in enumerate(order_mode.items(),start=1):

    table.cell(i,0).text=str(mode)
    table.cell(i,1).text=f"${val:,.2f}"

print("Slide 6 Created")

# ==========================================================
# SLIDE 7 : BUSINESS RECOMMENDATIONS
# ==========================================================

slide = prs.slides.add_slide(prs.slide_layouts[6])

add_title(
    slide,
    "Business Recommendations"
)

recommendations = [

"1. Increase inventory for the highest-selling products to avoid stock shortages.",

"2. Focus marketing campaigns on the top-performing counties.",

"3. Improve delivery performance for delayed orders (>7 days).",

"4. Encourage customers to use the highest-performing sales channels.",

"5. Introduce bundle offers to increase Average Order Value.",

"6. Collect customer feedback from low-rated orders to improve satisfaction.",

"7. Monitor weekly revenue trends to identify seasonal demand.",

"8. Build an automated reporting dashboard for management."

]

textbox = slide.shapes.add_textbox(
    Inches(0.7),
    Inches(1.0),
    Inches(12),
    Inches(5.5)
)

tf = textbox.text_frame

for i, rec in enumerate(recommendations):

    if i == 0:
        p = tf.paragraphs[0]
    else:
        p = tf.add_paragraph()

    p.text = rec
    p.font.size = Pt(20)

print("Slide 7 Created")

# ==========================================================
# SLIDE 8 : PROJECT SUMMARY
# ==========================================================

slide = prs.slides.add_slide(prs.slide_layouts[6])

add_title(
    slide,
    "Project Summary"
)

summary = slide.shapes.add_textbox(
    Inches(0.8),
    Inches(1.1),
    Inches(11),
    Inches(5)
)

tf = summary.text_frame

points = [

"Dataset Size : 2,400 Transactions",

"Revenue Analysed : $649K",

"Charts Created : 9",

"Python Scripts : 6",

"Dashboard : Automated",

"PDF Report : Automated",

"PowerPoint : Automatically Generated",

"Skills Demonstrated : Excel, Python, Pandas, Matplotlib, Data Cleaning, EDA, Reporting"

]

for i, txt in enumerate(points):

    if i == 0:
        p = tf.paragraphs[0]
    else:
        p = tf.add_paragraph()

    p.text = txt
    p.font.size = Pt(22)

print("Slide 8 Created")

# ==========================================================
# SLIDE 9 : THANK YOU
# ==========================================================

slide = prs.slides.add_slide(prs.slide_layouts[6])

title = slide.shapes.add_textbox(
    Inches(1),
    Inches(1.4),
    Inches(10),
    Inches(1)
)

p = title.text_frame.paragraphs[0]

p.text = "Thank You"

p.font.size = Pt(34)

p.font.bold = True

p.alignment = PP_ALIGN.CENTER

box = slide.shapes.add_textbox(
    Inches(1),
    Inches(2.7),
    Inches(10),
    Inches(2)
)

tf = box.text_frame

p = tf.paragraphs[0]

p.text = "Questions & Discussion"

p.font.size = Pt(24)

p.alignment = PP_ALIGN.CENTER

p = tf.add_paragraph()

p.text = "Rahul Jangra"

p.font.size = Pt(20)

p.alignment = PP_ALIGN.CENTER

print("Slide 9 Created")

# ==========================================================
# SAVE PRESENTATION
# ==========================================================

print()
print("=" * 60)
print("Saving PowerPoint...")
print("=" * 60)

prs.save(OUTPUT_FILE)

print()
print("=" * 60)
print("✅ POWERPOINT CREATED SUCCESSFULLY!")
print("=" * 60)
print()

print(f"Saved At : {OUTPUT_FILE}")

print()
print("Presentation Includes:")
print("✔ Cover Slide")
print("✔ Executive Dashboard")
print("✔ KPI Summary")
print("✔ Business Insights")
print("✔ Top Products")
print("✔ Revenue by Order Mode")
print("✔ Business Recommendations")
print("✔ Project Summary")
print("✔ Thank You Slide")

print()
print("=" * 60)
print("PROJECT COMPLETED SUCCESSFULLY 🚀")
print("=" * 60)