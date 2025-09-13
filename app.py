import streamlit as st
import pandas as pd
from openpyxl import load_workbook


FILE = "Teachers_Savings_Loan_Scheme_30Teachers.xlsx"

st.set_page_config(page_title="Teachers Saving & Loan Scheme", layout="wide")

st.title("🏫 Teachers Saving & Loan Scheme")

# Load workbook
wb = load_workbook(FILE)

# Dropdown to select teacher
teachers = [f"Teacher_{i}" for i in range(1, 31)]
teacher = st.selectbox("Select Teacher", teachers)

# Select month
months = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]
month = st.selectbox("Select Month", months)

# Inputs
contribution = st.number_input("Contribution (₹)", min_value=0, value=0)
payment = st.number_input("Loan Payment (₹)", min_value=0, value=0)
loan_taken = st.number_input("New Loan Taken (₹)", min_value=0, value=0)

if st.button("Submit Entry"):
    # Update contributions
    ws_contrib = wb["Contributions"]
    row_idx = teachers.index(teacher) + 2
    col_idx = months.index(month) + 2
    ws_contrib.cell(row=row_idx, column=col_idx, value=contribution)

    # Update loan sheet
    ws_loan = wb[f"{teacher}_Loan"]
    for row in range(2, 14):  # Jan–Dec
        if ws_loan.cell(row=row, column=1).value == month:
            if loan_taken > 0:
                ws_loan.cell(row=row, column=2, value=loan_taken)  # Opening Balance
            ws_loan.cell(row=row, column=3, value=payment)  # Payment Made
            break

    wb.save(FILE)
    st.success(f"✅ Data updated for {teacher} - {month}")

# Show teacher loan account
if st.checkbox("Show Loan Account for selected teacher"):
    ws = wb[f"{teacher}_Loan"]
    data = []
    for row in ws.iter_rows(min_row=2, max_row=13, values_only=True):
        data.append(row)
    df = pd.DataFrame(data, columns=["Month","Opening","Payment","Balance After Payment","Interest","Closing"])
    st.dataframe(df)

# Show summary
if st.checkbox("📊 Show Summary Dashboard"):
    ws = wb["Summary"]
    data = []
    for row in ws.iter_rows(min_row=2, max_row=31, values_only=True):
        data.append(row)
    df = pd.DataFrame(data, columns=["Teacher","Total Savings","Loan Taken","Loan Balance","Net Balance"])
    st.dataframe(df)