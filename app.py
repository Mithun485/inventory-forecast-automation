import streamlit as st
import pandas as pd
import numpy as np
from io import BytesIO

st.title("Inventory Forecast App")

st.sidebar.header("Forecast Parameters")

supplier_name = st.sidebar.text_input("Supplier Name", value="Frito-Lay")

moq_cases = st.sidebar.number_input("MOQ Cases", value=250, step=10)
lead_time_months = st.sidebar.number_input("Lead Time Months", value=0.5, step=0.1)

top_sku_count = st.sidebar.number_input("Top SKU Count", value=6, step=1)
mid_sku_count = st.sidebar.number_input("Mid SKU Count", value=15, step=1)

top_sku_moh = st.sidebar.number_input("Top SKU Target MoH", value=2.0, step=0.1)
mid_sku_moh = st.sidebar.number_input("Mid SKU Target MoH", value=1.5, step=0.1)
low_sku_moh = st.sidebar.number_input("Low SKU Target MoH", value=1.25, step=0.1)

weight_3m = st.sidebar.number_input("3M Avg Weight", value=0.50, step=0.05)
weight_6m = st.sidebar.number_input("6M Avg Weight", value=0.30, step=0.05)
weight_long = st.sidebar.number_input("Long Avg Weight", value=0.20, step=0.05)

safety_stock_factor = st.sidebar.number_input("Safety Stock Factor", value=0.50, step=0.05)

uploaded_file = st.file_uploader("Upload Supplier Excel File", type=["xlsx"])

st.write("### Current Settings")
st.write({
    "Supplier": supplier_name,
    "MOQ Cases": moq_cases,
    "Lead Time Months": lead_time_months,
    "Top SKU Count": top_sku_count,
    "Top SKU MoH": top_sku_moh,
    "Mid SKU MoH": mid_sku_moh,
    "Low SKU MoH": low_sku_moh,
    "3M Weight": weight_3m,
    "6M Weight": weight_6m,
    "Long Weight": weight_long,
    "Safety Stock Factor": safety_stock_factor
})

if uploaded_file is not None:
    df = pd.read_excel(uploaded_file)

    df.columns = df.columns.astype(str).str.strip()

    st.success("File uploaded successfully!")

    st.write("### Preview of Uploaded File")
    st.dataframe(df.head())
    print(df.columns.tolist())

    if st.button("Generate Forecast Recommendation"):

        month_cols = [c for c in df.columns if c[:4].isdigit() and "-" in c]
        month_cols = sorted(month_cols, reverse=True)

        current_month = month_cols[0]
        past_months = month_cols[1:]

        numeric_cols = ["Available", "Packsize", "New order", "On Order", "average", "St Dev"]

        for col in numeric_cols:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

        for col in month_cols:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

        df["use_current_month"] = df[current_month] > (0.5 * df["average"])

        def get_recent_columns(row, n):
            cols = month_cols if row["use_current_month"] else past_months
            return cols[:n]

        df["avg_3m"] = df.apply(lambda row: row[get_recent_columns(row, 3)].mean(), axis=1)
        df["avg_6m"] = df.apply(lambda row: row[get_recent_columns(row, 6)].mean(), axis=1)

        df["forecast_sales"] = (
            weight_3m * df["avg_3m"]
            + weight_6m * df["avg_6m"]
            + weight_long * df["average"]
        )

        df["forecast_sales"] = df["forecast_sales"].replace(0, np.nan)

        df["annual_sales_estimate"] = df["forecast_sales"] * 12
        df["sales_rank"] = df["annual_sales_estimate"].rank(ascending=False, method="first")

        def assign_target_moh(rank):
            if rank <= top_sku_count:
                return top_sku_moh
            elif rank <= mid_sku_count:
                return mid_sku_moh
            else:
                return low_sku_moh

        df["target_moh"] = df["sales_rank"].apply(assign_target_moh)

        df["safety_stock"] = df["St Dev"] * safety_stock_factor

        df["required_units"] = (
            df["forecast_sales"] * (lead_time_months + df["target_moh"])
            + df["safety_stock"]
            - df["Available"]
            - df["On Order"]
        )

        df["suggested_cases"] = np.ceil(df["required_units"] / df["Packsize"])
        df["suggested_cases"] = df["suggested_cases"].replace([np.inf, -np.inf], 0).fillna(0)
        df["suggested_cases"] = df["suggested_cases"].clip(lower=0).astype(int)

        total_cases = df["suggested_cases"].sum()

        if total_cases < moq_cases:
            extra_needed = int(moq_cases - total_cases)
            top_indexes = df.sort_values("sales_rank").head(int(top_sku_count)).index.tolist()

            i = 0
            while extra_needed > 0 and len(top_indexes) > 0:
                idx = top_indexes[i % len(top_indexes)]
                df.loc[idx, "suggested_cases"] += 1
                extra_needed -= 1
                i += 1

        df["projected_moh_after_order"] = (
            (df["Available"] + (df["suggested_cases"] * df["Packsize"]) + df["On Order"])
            / df["forecast_sales"]
        ) - lead_time_months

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

        result_df = df[output_cols]

        st.write("### Forecast Recommendation")
        st.dataframe(result_df)

        st.write("### Summary")
        st.write(f"Total Suggested Cases: {df['suggested_cases'].sum()}")

        output = BytesIO()

        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name="Full Data", index=False)
            result_df.to_excel(writer, sheet_name="Order Recommendation", index=False)

        st.download_button(
            label="Download Excel Recommendation",
            data=output.getvalue(),
            file_name=f"{supplier_name}_Order_Recommendation.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

