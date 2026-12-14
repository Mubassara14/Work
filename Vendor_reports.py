import re
from datetime import date, timedelta
import pandas as pd
import streamlit as st
from exporter import build_docx, build_pdf

st.set_page_config(page_title="Knockit Payout Generator", layout="wide")
st.title("Knockit – Weekly Vendor Payout")

# 1. Inputs
col1, col2, col3 = st.columns(3)
with col1:
    vendor = st.text_input("Vendor Name", "Bunchies")
    show_charts = st.checkbox("Include Analysis Charts", value=False)
with col2:
    dates = st.date_input(
        "Report Date Range",
        value=(date(2026, 10, 1), date(2026, 11, 30)),
        format="DD/MM/YYYY",
    )
    if isinstance(dates, tuple) and len(dates) == 2:
        date_range = f"{dates[0].strftime('%d/%m/%Y')} - {dates[1].strftime('%d/%m/%Y')}"
    else:
        d = dates[0] if isinstance(dates, tuple) else dates
        date_range = d.strftime("%d/%m/%Y")
with col3:
    payout_dt = st.date_input("Pay-out Date", value=date.today() + timedelta(days=1), format="DD/MM/YYYY")
    payout_date = payout_dt.strftime("%d/%m/%Y")

raw_text = st.text_area("Paste Raw Order Data Here", height=200)

st.subheader("Custom Refunds (Optional)")
refunds_df = st.data_editor(
    pd.DataFrame([{"Order ID": "", "Refund Issued (£)": 0.0}]),
    num_rows="dynamic",
    use_container_width=True,
    hide_index=True,
)

if st.button("Generate Report", type="primary"):
    st.session_state["generated"] = True

# 2. Parse & Calculate
if st.session_state.get("generated") and raw_text.strip():
    blocks = re.split(r"(?=Order #\d+)", raw_text.strip())
    completed, cancelled = [], []

    for block in blocks:
        id_m = re.search(r"Order #(\d+)", block)
        amt_m = re.search(r"£([\d.,]+)", block)
        type_m = re.search(r"•\s*\d+\s*items?\s*•\s*(\w+)", block, re.IGNORECASE)

        if not (id_m and amt_m):
            continue

        order_id = id_m.group(1)
        order_type = type_m.group(1).capitalize() if type_m else "Takeaway"
        amount = float(amt_m.group(1).replace(",", ""))

        if "Cancelled" in block:
            cancelled.append(order_id)
        elif "Completed" in block:
            gw_fee = round(amount * 0.015 + 0.20, 2)
            knockit_fee = 0.50
            after = round(amount - gw_fee - knockit_fee, 2)
            completed.append({
                "Order ID": order_id,
                "Order Type": order_type,
                "Order Amount (£)": amount,
                "Gateway Fee (£)": gw_fee,
                "Knockit Charges (£)": knockit_fee,
                "After Deduction (£)": after,
            })

    if completed:
        df = pd.DataFrame(completed)
        r_clean = refunds_df.copy()
        r_clean["Order ID"] = r_clean["Order ID"].fillna("").astype(str).str.strip()
        r_clean["Refund Issued (£)"] = pd.to_numeric(r_clean["Refund Issued (£)"], errors="coerce").fillna(0.0)
        refund_amt = float(r_clean.loc[r_clean["Order ID"] != "", "Refund Issued (£)"].sum())

        total_payout = round(float(df["After Deduction (£)"].sum()), 2)
        final_settlement = round(total_payout - refund_amt, 2)

        st.subheader(f"Order Summary — {len(df)} Completed Orders")
        st.dataframe(df, use_container_width=True, hide_index=True)

        if cancelled:
            st.caption(f"Excluded cancelled orders: #{', #'.join(cancelled)}")

        c1, c2, c3 = st.columns(3)
        c1.metric("Total After Deduction", f"£{total_payout:.2f}")
        c2.metric("Less Refunds", f"£{refund_amt:.2f}")
        c3.metric("Final Settlement", f"£{final_settlement:.2f}")

        if show_charts:
            st.subheader("Order & Fee Breakdown")
            chart_df = df.set_index("Order ID")[["After Deduction (£)", "Gateway Fee (£)", "Knockit Charges (£)"]]
            st.bar_chart(chart_df)

        # 3. Export Buttons
        st.subheader("Download Statement")
        b1, b2 = st.columns(2)
        safe_name = f"{vendor}_{date_range.replace('/', '-').replace(' ', '')}"
        with b1:
            st.download_button(
                "Download DOCX",
                data=build_docx(vendor, date_range, payout_date, df, refunds_df, cancelled),
                file_name=f"{safe_name}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
        with b2:
            st.download_button(
                "Download PDF",
                data=build_pdf(vendor, date_range, payout_date, df, refunds_df, cancelled),
                file_name=f"{safe_name}.pdf",
                mime="application/pdf",
            )
    else:
        st.warning("No completed orders found in the pasted text.")