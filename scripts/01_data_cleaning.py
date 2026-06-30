# ================================================
# FILE 1: DATA CLEANING
# Project: E-Commerce Sales Analysis
# ================================================

import pandas as pd
import numpy as np
import os

print("=" * 50)
print("   E-COMMERCE DATA CLEANING STARTED")
print("=" * 50)

# ── STEP 1: Load Data ────────────────────────────
print("\n📂 Loading data...")

df = pd.read_excel('data/Ecommerce_Dashboard_v2.xlsx',
                   sheet_name='Cleaned Data')

print(f"✅ Data loaded successfully!")
print(f"   Rows: {len(df)}")
print(f"   Columns: {len(df.columns)}")

# ── STEP 2: Basic Info ───────────────────────────
print("\n📋 COLUMN NAMES:")
for col in df.columns:
    print(f"   → {col}")

print("\n📊 DATA TYPES:")
print(df.dtypes)

# ── STEP 3: Missing Values ───────────────────────
print("\n🔍 MISSING VALUES CHECK:")
missing = df.isnull().sum()
missing_pct = (missing / len(df) * 100).round(2)

missing_report = pd.DataFrame({
    'Column': missing.index,
    'Missing Count': missing.values,
    'Missing %': missing_pct.values
})

missing_found = missing_report[
    missing_report['Missing Count'] > 0
]

if len(missing_found) > 0:
    print(missing_found.to_string(index=False))
else:
    print("   ✅ No missing values found!")

# ── STEP 4: Duplicate Check ──────────────────────
print("\n🔍 DUPLICATE CHECK:")
duplicates = df.duplicated().sum()
print(f"   Duplicate rows: {duplicates}")

if duplicates > 0:
    df = df.drop_duplicates()
    print(f"   ✅ Duplicates removed!")

# ── STEP 5: Fix Date Columns ─────────────────────
print("\n📅 FIXING DATE COLUMNS...")
df['Order Date'] = pd.to_datetime(df['Order Date'])
df['Ship Date']  = pd.to_datetime(df['Ship Date'])
print("   ✅ Dates fixed!")

# ── STEP 6: Add Derived Columns ──────────────────
print("\n➕ ADDING DERIVED COLUMNS...")

df['Month_Num']  = df['Order Date'].dt.month
df['Month_Name'] = df['Order Date'].dt.strftime('%b')
df['Week_Num']   = df['Weeknum']
df['Quarter']    = df['Order Date'].dt.quarter

# Fix Gender
df['Gender_Clean'] = df['Customer Gender'].map({
    'M': 'Male',
    'F': 'Female',
    'O': 'Other'
}).fillna('Unknown')

print("   ✅ Month_Num added")
print("   ✅ Month_Name added")
print("   ✅ Quarter added")
print("   ✅ Gender_Clean added")

# ── STEP 7: Delivery Outlier Flag ────────────────
print("\n🚩 FLAGGING DELIVERY OUTLIERS...")
df['Delivery_Flag'] = df['Days to Deliver'].apply(
    lambda x: 'Outlier' if x > 7 else 'Normal'
)
outliers = df[df['Delivery_Flag'] == 'Outlier']
print(f"   Outliers found: {len(outliers)}")

# ── STEP 8: Amount Validation ────────────────────
print("\n✔️  VALIDATING AMOUNT COLUMN...")
df['Amount_Check'] = (
    df['Quantity'] * df['Unit Price']
).round(2)

mismatch = df[
    df['Amount'].round(2) != df['Amount_Check']
]
print(f"   Amount mismatches: {len(mismatch)}")

# ── STEP 9: Summary Stats ────────────────────────
print("\n📈 SUMMARY STATISTICS:")
print(f"   Total Revenue:  ${df['Amount'].sum():,.2f}")
print(f"   Total Orders:   {len(df):,}")
print(f"   Total Quantity: {df['Quantity'].sum():,}")
print(f"   Avg Order Value:${df['Amount'].mean():,.2f}")
print(f"   Avg Rating:     {df['Rating C'].mean():.2f}")
print(f"   Avg Delivery:   {df['Days to Deliver'].mean():.2f} days")

# ── STEP 10: Save Cleaned File ───────────────────
print("\n💾 SAVING CLEANED DATA...")
output_path = 'outputs/reports/cleaned_data_python.xlsx'
df.to_excel(output_path, index=False)
print(f"   ✅ Saved: {output_path}")

print("\n" + "=" * 50)
print("   DATA CLEANING COMPLETE!")
print("=" * 50)