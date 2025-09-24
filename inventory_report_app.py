# inventory_report_app.py

import streamlit as st
import pandas as pd
from io import BytesIO
from datetime import datetime, timedelta

st.set_page_config(page_title="Inventory Report Generator", layout="wide")

st.title("📦 Inventory Report Generator")
st.markdown("""
Upload your **Master Excel file** and **Client Excel file** to generate a clean inventory report.
""")

# ----------- File Uploads -----------
uploaded_master = st.file_uploader("Upload Master Excel File", type=["xlsx"], key="master")
uploaded_client = st.file_uploader("Upload Client Excel File", type=["xlsx"], key="client")

today = datetime.today().date()

# Optional: Date override
with st.expander("📅 Optional: Override 'Today' Date"):
    custom_today = st.date_input("Choose custom date", today)
    if custom_today:
        today = custom_today

# ----------- Process Button -----------
if uploaded_master and uploaded_client:
    if st.button("🚀 Generate Report"):
        with st.spinner("Processing data..."):

            # Load data
            master = pd.read_excel(uploaded_master, sheet_name=0, engine="openpyxl")
            client = pd.read_excel(uploaded_client, sheet_name=0, engine="openpyxl")

            # Clean headers and ITEM #
            master.columns = master.columns.str.strip().str.upper()
            client.columns = client.columns.str.strip()
            master["ITEM #"] = master["ITEM #"].astype(str).str.strip().str.lstrip("0")
            client["ITEM #"] = client["ITEM #"].astype(str).str.strip().str.lstrip("0")

            # Convert dates
            master["ORDER DATE"] = pd.to_datetime(master["ORDER DATE"], errors="coerce")
            master["DUE DATE"] = pd.to_datetime(master["DUE DATE"], errors="coerce")

            # Last Delivery info
            valid_master = master.dropna(subset=["DUE DATE"])
            last_delivery = (
                valid_master.loc[valid_master.groupby("ITEM #")["DUE DATE"].idxmax(),
                                 ["ITEM #", "DUE DATE", "QTY"]]
                .rename(columns={"DUE DATE": "Last Delivery", "QTY": "Last Qty"})
            )

            # Total same item (this year)
            current_year = today.year
            same_item = (
                master[master["ORDER DATE"].dt.year == current_year]
                .groupby("ITEM #", as_index=False)["QTY"].sum()
                .rename(columns={"QTY": "Total same item"})
            )

            # Merge
            df = client.merge(last_delivery, on="ITEM #", how="left").merge(same_item, on="ITEM #", how="left")
            df["Last Delivery"] = df["Last Delivery"].fillna(pd.NaT)
            df["Last Qty"] = df["Last Qty"].fillna(0)
            df["Total same item"] = df["Total same item"].fillna(0)

            # Formulas
            E = df["Weekly Sales"].replace(0, pd.NA)
            F = df["Total On Hand"]
            G = df["Total SO"]
            O = df["Total same item"] + F - G
            df["Stock + Ordered"] = O

            df["Weeks in Stock"] = (F - G) / E
            df["Months in Stock"] = df["Weeks in Stock"] / 4.25
            df["Under/Over"] = df["Months in Stock"] - 2

            df["Weeks in Supply"] = O / E
            df["Months in Supply"] = df["Weeks in Supply"] / 4.25
            df["Under/Over2"] = df["Months in Supply"] - 3.85
            df["Suggested Order Qty"] = -df["Under/Over2"] * 4.25 * E

            df["To reach 0 (wks)"] = (O / E).fillna(0)
            df["Day 0"] = pd.to_datetime(today) + pd.to_timedelta(df["To reach 0 (wks)"] * 7, unit="D")
            df["Day 0"] = df["Day 0"].dt.date  # Remove time of day
            df["Re order"] = pd.to_datetime(df["Day 0"]) - timedelta(weeks=11)
            df["Place order 1"] = pd.to_datetime(df["Re order"]) - timedelta(weeks=12)
            df["Before today"] = (pd.to_datetime(df["Place order 1"]) - pd.to_datetime(today)).dt.days
            df["Re orders no."] = (df["Last Qty"] / E) * 7

            df["2"] = pd.to_datetime(df["Place order 1"]) + pd.to_timedelta(df["Re orders no."], unit="D")
            df["3"] = df["2"] + pd.to_timedelta(df["Re orders no."], unit="D")
            df["4"] = df["3"] + pd.to_timedelta(df["Re orders no."], unit="D")

            # Remove time from dates
            date_cols = ["Last Delivery", "Day 0", "Re order", "Place order 1", "2", "3", "4"]
            for col in date_cols:
                if col in df.columns:
                    df[col] = pd.to_datetime(df[col], errors="coerce").dt.date

            # Round numbers
            num_cols = [
                "Weeks in Stock", "Months in Stock", "Under/Over",
                "Stock + Ordered", "Weeks in Supply", "Months in Supply",
                "Under/Over2", "Suggested Order Qty", "To reach 0 (wks)",
                "Before today", "Re orders no."
            ]
            for col in num_cols:
                if col in df.columns:
                    df[col] = pd.to_numeric(df[col], errors="coerce").round(2)

            # Column order
            final_cols = [
                "ITEM #", "PO/LOT", "Last Delivery", "Week No.", "Weekly Sales",
                "Total On Hand", "Total SO", "", "Weeks in Stock", "Months in Stock",
                "Under/Over", "Last Qty", "Today", "Today Week", "Total same item",
                "Stock + Ordered", "Weeks in Supply", "Months in Supply", "Under/Over2",
                "Suggested Order Qty", "To reach 0 (wks)", "Day 0", "Re order",
                "Place order 1", "Before today", "Re orders no.", "2", "3", "4"
            ]
            final_cols = [c for c in final_cols if c in df.columns or c == ""]
            df = df.reindex(columns=final_cols)

            # Output to Excel in memory
            output = BytesIO()
            with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
                df.to_excel(writer, index=False, sheet_name="Inventory Report")
            output.seek(0)

        st.success("✅ Report generated!")

        # Display dataframe
        st.dataframe(df, use_container_width=True)

        # Download
        st.download_button(
            label="📥 Download Excel Report",
            data=output,
            file_name=f"inventory_report_{today.strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
else:
    st.warning("Please upload both files to proceed.")
