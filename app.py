import streamlit as st
import pandas as pd
import io

st.set_page_config(page_title="Accounts & Order Reconciler", page_icon="📊")

st.title("📊 Orders, Bills & Payments Automation")
st.write("Upload your 4 Excel sheets below to automatically detect mismatches, missed bills, and payment dues.")

# 1. File Uploaders for users
col1, col2 = st.columns(2)
with col1:
    orders_file = st.file_uploader("1. Upload Orders (.xlsx)", type=["xlsx"])
    bills_file = st.file_uploader("3. Upload Bills (.xlsx)", type=["xlsx"])
with col2:
    deliveries_file = st.file_uploader("2. Upload Deliveries (.xlsx)", type=["xlsx"])
    payments_file = st.file_uploader("4. Upload Payments (.xlsx)", type=["xlsx"])

# 2. Process when all 4 files are uploaded
if orders_file and deliveries_file and bills_file and payments_file:
    if st.button("🔍 Compare & Generate Report", type="primary"):
        orders = pd.read_excel(orders_file)
        deliveries = pd.read_excel(deliveries_file)
        bills = pd.read_excel(bills_file)
        payments = pd.read_excel(payments_file)

        # Merge sheets
        df = orders.merge(deliveries, on='Order_ID', how='outer')
        df = df.merge(bills, on='Order_ID', how='outer')
        df = df.merge(payments, on='Order_ID', how='outer')

        # Clean currency values
        for col in ['Order_Amount', 'Bill_Amount', 'Paid_Amount']:
            df[col] = df[col].astype(str).str.replace('$', '', regex=False).str.replace(',', '', regex=False)
            df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0).round(2)

        df['Due_Amount'] = (df['Bill_Amount'] - df['Paid_Amount']).round(2)

        def check_issues(row):
            issues = []
            status = str(row['Delivery_Status']).strip()
            if status == 'Cancelled':
                if row['Bill_Amount'] > 0 or row['Paid_Amount'] > 0:
                    issues.append('Cancelled Order Billed/Paid')
                else:
                    return 'Cancelled (OK)'
            if status == 'Delivered' and row['Bill_Amount'] == 0:
                issues.append('Missed Bill')
            if row['Order_Amount'] != row['Bill_Amount']:
                issues.append('Order & Bill Mismatch')
            if row['Due_Amount'] > 0:
                issues.append('Payment Due')
            if row['Due_Amount'] < 0:
                issues.append('Overpaid')
            return ', '.join(issues) if issues else 'All Matched'

        df['Status_Report'] = df.apply(check_issues, axis=1)
        mismatches = df[~df['Status_Report'].isin(['All Matched', 'Cancelled (OK)'])]

        st.success(f"Done! Found {len(mismatches)} issues.")
        st.dataframe(mismatches)

        # Prepare Excel download button
        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
            mismatches.to_excel(writer, index=False, sheet_name='Mismatch_Report')
        
        st.download_button(
            label="📥 Download Mismatch Report (.xlsx)",
            data=buffer.getvalue(),
            file_name="Mismatch_Report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
