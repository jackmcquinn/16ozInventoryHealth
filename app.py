from __future__ import annotations

from decimal import Decimal

import altair as alt
import pandas as pd
import streamlit as st

from stale_inventory_report import (
    CATEGORY_RULES,
    build_report,
    load_inventory_rows,
    load_sales_rows,
    read_spreadsheet_bytes,
    report_to_csv_text,
    report_to_rows,
)


HEALTH_COLORS = {
    "Dead Stock": "#2f3437",
    "Stale": "#c85c5c",
    "Slow Moving": "#e6b84f",
    "Healthy": "#5fa777",
}


st.set_page_config(
    page_title="16oz Inventory Health",
    layout="wide",
)


def money(value: Decimal) -> str:
    return f"${value:,.2f}"


def load_uploaded_files(inventory_file, sales_file):
    inventory_rows = read_spreadsheet_bytes(inventory_file.getvalue(), inventory_file.name)
    sales_rows = read_spreadsheet_bytes(sales_file.getvalue(), sales_file.name)
    inventory = load_inventory_rows(inventory_rows)
    sales = load_sales_rows(sales_rows)
    report = build_report(inventory, sales)
    return inventory, sales, report


def health_summary_frame(report_rows: list[dict[str, object]]) -> pd.DataFrame:
    df = pd.DataFrame(report_rows)
    if df.empty:
        return df

    value = pd.to_numeric(df["Total Value"], errors="coerce").fillna(0)
    grouped = (
        df.assign(_value=value)
        .groupby("Health", as_index=False)
        .agg(**{"SKU Count": ("Name", "count"), "Inventory Value": ("_value", "sum")})
    )
    total_value = value.sum()
    grouped["% of Inventory Value"] = (
        grouped["Inventory Value"] / total_value if total_value else 0
    ).map(lambda item: f"{item:.1%}")
    grouped["Inventory Value"] = grouped["Inventory Value"].map(lambda item: f"${item:,.2f}")

    order = ["Dead Stock", "Stale", "Slow Moving", "Healthy"]
    grouped["_order"] = grouped["Health"].map({name: index for index, name in enumerate(order)})
    return grouped.sort_values("_order").drop(columns="_order")


def health_value_chart_frame(report_rows: list[dict[str, object]]) -> pd.DataFrame:
    df = pd.DataFrame(report_rows)
    if df.empty:
        return df

    value = pd.to_numeric(df["Total Value"], errors="coerce").fillna(0)
    grouped = (
        df.assign(value=value)
        .groupby("Health", as_index=False)
        .agg(**{"Inventory Value": ("value", "sum")})
    )
    grouped = grouped[grouped["Inventory Value"] > 0]

    order = ["Dead Stock", "Stale", "Slow Moving", "Healthy"]
    grouped["_order"] = grouped["Health"].map({name: index for index, name in enumerate(order)})
    grouped = grouped.sort_values("_order").drop(columns="_order")
    total_value = grouped["Inventory Value"].sum()
    grouped["Percent"] = grouped["Inventory Value"] / total_value if total_value else 0
    grouped["Percent Label"] = grouped["Percent"].map(lambda value: f"{value:.0%}")
    return grouped


st.title("16oz Inventory Health")
st.caption("Analyze 16oz available inventory against the last 90 days of sales movement.")

st.subheader("Category Logic")
st.dataframe(
    pd.DataFrame(CATEGORY_RULES).rename(columns={"health": "Category", "logic": "Logic"}),
    hide_index=True,
    use_container_width=True,
)

with st.sidebar:
    st.header("Upload Reports")
    inventory_file = st.file_uploader(
        "Available inventory export: Available 16oz Inventory",
        type=["xls", "xlsx", "xlsm", "xml"],
    )
    sales_file = st.file_uploader(
        "Last 90 days sales export: brittany sales by component",
        type=["xls", "xlsx", "xlsm", "xml"],
    )
    st.divider()
    st.caption("Accepted file types: .xls, .xlsx, .xlsm, and NetSuite XML Spreadsheet exports.")
    st.caption("Expected inventory columns: Name, Available, Total Value.")
    st.caption("Expected sales columns: Item Name, Sum of Total Item Quantity.")

if not inventory_file or not sales_file:
    st.info("Upload both reports to generate inventory health results.")
    st.stop()

try:
    inventory, sales, report = load_uploaded_files(inventory_file, sales_file)
except Exception as exc:
    st.error(f"Could not analyze the uploaded files: {exc}")
    st.stop()

rows = report_to_rows(report)
df = pd.DataFrame(rows)

total_value = sum((row.total_value or Decimal(0)) for row in report)
total_available = sum(row.available for row in report)
matched_sales_items = sum(1 for key in sales if key in inventory)
unmatched_sales_items = len(set(sales) - set(inventory))

metric_cols = st.columns(4)
metric_cols[0].metric("Inventory SKUs", f"{len(inventory):,}")
metric_cols[1].metric("Available Units", f"{total_available:,}")
metric_cols[2].metric("Inventory Value", money(total_value))
metric_cols[3].metric("Matched Sales Items", f"{matched_sales_items:,}")

st.caption(f"{unmatched_sales_items:,} sales items were outside this inventory report and excluded from health scoring.")

st.subheader("Inventory Value by Health Category")
chart_df = health_value_chart_frame(rows)
if chart_df.empty:
    st.info("No inventory value available to chart.")
else:
    chart = (
        alt.Chart(chart_df)
        .mark_arc(innerRadius=70)
        .encode(
            theta=alt.Theta("Inventory Value:Q"),
            color=alt.Color(
                "Health:N",
                scale=alt.Scale(
                    domain=list(HEALTH_COLORS),
                    range=list(HEALTH_COLORS.values()),
                ),
                legend=alt.Legend(orient="bottom"),
            ),
            tooltip=[
                alt.Tooltip("Health:N", title="Category"),
                alt.Tooltip("Inventory Value:Q", title="Inventory Value", format="$,.2f"),
                alt.Tooltip("Percent:Q", title="Percent", format=".1%"),
            ],
        )
        .properties(height=360)
    )
    st.altair_chart(chart, use_container_width=True)

st.subheader("Health Summary")
st.dataframe(health_summary_frame(rows), hide_index=True, use_container_width=True)

st.subheader("Inventory Detail")
health_options = ["All"] + sorted(df["Health"].unique().tolist())
selected_health = st.selectbox("Health filter", health_options)

filtered = df if selected_health == "All" else df[df["Health"] == selected_health]
st.dataframe(filtered, hide_index=True, use_container_width=True)

st.download_button(
    "Download CSV Report",
    report_to_csv_text(report),
    file_name="inventory_health_report.csv",
    mime="text/csv",
)
