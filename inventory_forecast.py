
import pandas as pd
import numpy as np
from pathlib import Path

# =========================
# CONFIG - CHANGE THESE ONLY
# =========================

SUPPLIER_NAME = "Frito-Lay"

INPUT_FILE = Path("C:/Users/pavan/OneDrive/Documents/Forecast_Automation/input/Frito-Lay.xlsx")
OUTPUT_FILE = Path("C:/Users/pavan/OneDrive/Documents/Forecast_Automation/Output/Frito-Lay_Order_Recommendation.xlsx")

LEAD_TIME_MONTHS = 0.5          # same as your S1 logic
MOQ_CASES = 250

TOP_SKU_COUNT = 6               # change to 5, 6, 10 etc.
TOP_SKU_TARGET_MOH = 2.0
MID_SKU_TARGET_MOH = 1.3
LOW_SKU_TARGET_MOH = 1.05

MID_SKU_COUNT = 15

# Forecast weights - tune by supplier
WEIGHT_3M = 0.30
WEIGHT_6M = 0.50
WEIGHT_LONG = 0.20

SAFETY_STOCK_FACTOR = 0.30      # 0.5 x St Dev


# =========================
# LOAD FILE
# =========================

df = pd.read_excel(INPUT_FILE)

# Clean column names
df.columns = df.columns.astype(str).str.strip()

# Monthly columns look like 2026-06, 2026-05, etc.
month_cols = [c for c in df.columns if c[:4].isdigit() and "-" in c]

# Sort newest to oldest
month_cols = sorted(month_cols, reverse=True)

# Exclude current month unless it is strong enough
current_month = month_cols[0]
past_months = month_cols[1:]

# Convert important columns to numeric
numeric_cols = ["Available", "Packsize", "New order", "On Order", "average", "St Dev"]

for col in numeric_cols:
    if col in df.columns:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

for col in month_cols:
    df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)


# =========================
# DEMAND CALCULATION
# =========================

# Rule: use current month only if sales > 50% of long-term average
df["use_current_month"] = df[current_month] > (0.5 * df["average"])

def get_recent_columns(row, n):
    cols = month_cols if row["use_current_month"] else past_months
    return cols[:n]

df["avg_3m"] = df.apply(lambda row: row[get_recent_columns(row, 3)].mean(), axis=1)
df["avg_6m"] = df.apply(lambda row: row[get_recent_columns(row, 6)].mean(), axis=1)

df["forecast_sales"] = (
    WEIGHT_3M * df["avg_3m"]
    + WEIGHT_6M * df["avg_6m"]
    + WEIGHT_LONG * df["average"]
)

# Avoid divide-by-zero
df["forecast_sales"] = df["forecast_sales"].replace(0, np.nan)


# =========================
# SKU RANKING
# ========================= 

df["annual_sales_estimate"] = df["forecast_sales"] * 12
df["sales_rank"] = df["annual_sales_estimate"].rank(ascending=False, method="first")

def assign_target_moh(rank):
    if rank <= TOP_SKU_COUNT:
        return TOP_SKU_TARGET_MOH
    elif rank <= MID_SKU_COUNT:
        return MID_SKU_TARGET_MOH
    else:
        return LOW_SKU_TARGET_MOH

df["target_moh"] = df["sales_rank"].apply(assign_target_moh)


# =========================
# ORDER CALCULATION
# =========================

df["safety_stock"] = df["St Dev"] * SAFETY_STOCK_FACTOR

df["required_units"] = (
    df["forecast_sales"] * (LEAD_TIME_MONTHS + df["target_moh"])
    + df["safety_stock"]
    - df["Available"]
    - df["On Order"]
)

df["suggested_cases"] = np.ceil(df["required_units"] / df["Packsize"])
df["suggested_cases"] = df["suggested_cases"].replace([np.inf, -np.inf], 0).fillna(0)
df["suggested_cases"] = df["suggested_cases"].clip(lower=0).astype(int)


# =========================
# MOQ ADJUSTMENT
# =========================

total_cases = df["suggested_cases"].sum()

if total_cases < MOQ_CASES:
    extra_needed = MOQ_CASES - total_cases

    # Add extra cases to top SKUs first
    top_indexes = df.sort_values("sales_rank").head(TOP_SKU_COUNT).index.tolist()

    i = 0
    while extra_needed > 0:
        idx = top_indexes[i % len(top_indexes)]
        df.loc[idx, "suggested_cases"] += 1
        extra_needed -= 1
        i += 1


# =========================
# FINAL MOH AFTER ORDER
# =========================

df["projected_moh_after_order"] = (
    (df["Available"] + (df["suggested_cases"] * df["Packsize"]) + df["On Order"])
    / df["forecast_sales"]
) - LEAD_TIME_MONTHS

df["projected_moh_after_order"] = df["projected_moh_after_order"].replace([np.inf, -np.inf], np.nan)


# =========================
# EXPORT OUTPUT
# =========================

output_cols = [
    "Part Number",
    "Description",
    "Available",
    "Packsize",
    "On Order",
    "average",
    "avg_3m",
    "avg_6m",
    "forecast_sales",
    "St Dev",
    "sales_rank",
    "target_moh",
    "suggested_cases",
    "projected_moh_after_order",
]

output_cols = [c for c in output_cols if c in df.columns]

summary = pd.DataFrame({
    "Metric": ["Supplier", "MOQ Cases", "Final Suggested Cases"],
    "Value": [SUPPLIER_NAME, MOQ_CASES, df["suggested_cases"].sum()]
})

with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
    df.to_excel(writer, sheet_name="Full Data", index=False)
    df[output_cols].to_excel(writer, sheet_name="Order Recommendation", index=False)
    summary.to_excel(writer, sheet_name="Summary", index=False)

print("Done.")
print(f"Output saved to: {OUTPUT_FILE}")
print(f"Total suggested cases: {df['suggested_cases'].sum()}")
