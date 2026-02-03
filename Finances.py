import streamlit as st
import pandas as pd
from datetime import datetime, timedelta
import calendar
import gspread
from google.oauth2.service_account import Credentials
from io import BytesIO

# =============================================================================
# Core forecast logic (unchanged)
# =============================================================================
def generate_forecast(
    initial_balance: float,
    start_date: datetime,
    end_date: datetime,
    deposit_amount: float,
    monthly_bill_items: list[tuple[int, str, float]],
    jody_first_paydate: datetime,
    eric_first_paydate: datetime,
    occasional_text: str,
    additional_every_pay: list[tuple[str, float]],
    additional_jody_pay: list[tuple[str, float]],
    additional_eric_pay: list[tuple[str, float]]
) -> pd.DataFrame:
    fixed_bills = {}
    for day, name, amount in monthly_bill_items:
        if name.strip():
            fixed_bills.setdefault(day, []).append((name, -amount))

    every_pay_expenses = additional_every_pay
    jody_only_expenses = additional_jody_pay
    eric_only_expenses = additional_eric_pay

    jody_paydates = []
    date = jody_first_paydate
    while date <= end_date:
        if date >= start_date:
            jody_paydates.append(date)
        date += timedelta(days=14)

    eric_paydates = []
    date = eric_first_paydate
    while date <= end_date:
        if date >= start_date:
            eric_paydates.append(date)
        date += timedelta(days=14)

    def get_due_date(year, month, day):
        try:
            return datetime(year, month, day)
        except ValueError:
            _, last_day = calendar.monthrange(year, month)
            return datetime(year, month, last_day)

    occasional_transactions = []
    if occasional_text.strip():
        for line in occasional_text.splitlines():
            line = line.strip()
            if not line or line.startswith('#'):
                continue
            parts = line.split(',', 2)
            if len(parts) != 3:
                continue
            try:
                occ_date = datetime.strptime(parts[0].strip(), '%Y-%m-%d')
                occ_name = parts[1].strip()
                occ_amount = float(parts[2].strip())
                if start_date <= occ_date <= end_date and occ_name.strip():
                    occasional_transactions.append({'date': occ_date, 'bill': occ_name, 'amount': occ_amount})
            except:
                pass

    transactions = []
    for pay_date in jody_paydates:
        transactions.append({'date': pay_date, 'bill': 'Deposit - Jody', 'amount': deposit_amount})
        for name, amt in every_pay_expenses:
            transactions.append({'date': pay_date, 'bill': name, 'amount': amt})
        for name, amt in jody_only_expenses:
            transactions.append({'date': pay_date, 'bill': name, 'amount': amt})

    for pay_date in eric_paydates:
        transactions.append({'date': pay_date, 'bill': 'Deposit - Eric', 'amount': deposit_amount})
        for name, amt in every_pay_expenses:
            transactions.append({'date': pay_date, 'bill': name, 'amount': amt})
        for name, amt in eric_only_expenses:
            transactions.append({'date': pay_date, 'bill': name, 'amount': amt})

    current_month = start_date.replace(day=1)
    while current_month <= end_date:
        y, m = current_month.year, current_month.month
        for day, bills in fixed_bills.items():
            due_date = get_due_date(y, m, day)
            if start_date <= due_date <= end_date:
                for name, amt in bills:
                    transactions.append({'date': due_date, 'bill': name, 'amount': amt})
        if m == 12:
            current_month = current_month.replace(year=y + 1, month=1)
        else:
            current_month = current_month.replace(month=m + 1)

    transactions.extend(occasional_transactions)
    transactions.sort(key=lambda x: (x['date'], -x['amount']))

    balance = initial_balance
    rows = [{
        'Date': start_date.strftime('%Y-%m-%d'),
        'Bill/Payday': 'Starting Balance',
        'Amount': 0.00,
        'Balance': round(balance, 2)
    }]
    for t in transactions:
        balance += t['amount']
        rows.append({
            'Date': t['date'].strftime('%Y-%m-%d'),
            'Bill/Payday': t['bill'],
            'Amount': round(t['amount'], 2),
            'Balance': round(balance, 2)
        })
    return pd.DataFrame(rows)


def parse_recurring(text: str) -> list[tuple[str, float]]:
    items = []
    for line in text.splitlines():
        line = line.strip()
        if not line or line.startswith('#'):
            continue
        parts = line.split(',', 1)
        if len(parts) == 2:
            name = parts[0].strip()
            try:
                amt = float(parts[1].strip())
                if name:
                    items.append((name, amt))
            except:
                pass
    return items


# =============================================================================
# Streamlit App
# =============================================================================
st.set_page_config(page_title="Jones Family Bills Forecast", layout="wide")
st.title("Jones Family Bills Forecast - 2026")

scopes = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]

try:
    creds = Credentials.from_service_account_info(st.secrets["gcp_service_account"], scopes=scopes)
except:
    creds = Credentials.from_service_account_file("credentials.json", scopes=scopes)

gc = gspread.authorize(creds)

SHEET_ID = "1KHOg-0Qp1jq2PVGnV9pL5z3eU4TXG97FDdkzGbw-iPY"

try:
    sh = gc.open_by_key(SHEET_ID)
except Exception as e:
    st.error(f"Could not open sheet: {str(e)}")
    st.stop()


def get_or_create_worksheet(sh, title, headers=None, default_rows=None):
    try:
        ws = sh.worksheet(title)
    except gspread.exceptions.WorksheetNotFound:
        ws = sh.add_worksheet(title=title, rows=200, cols=20)
        if headers:
            ws.append_row(headers)
        if default_rows:
            for row in default_rows:
                ws.append_row(row)
    return ws


# Default values
default_general_row = ["511.17", "1700.00", "2026-02-02", "2026-12-31", "2026-02-05", "2026-02-13"]
default_every = "# Examples (negative = expense, positive = revenue/credit):\nFood,-200.00\nGas,-150.00\nDog Food,-50.00"
default_jody = "# Examples:\nCleaner,-100.00\n1/2 Student Loans,-270.00"
default_eric = "# Examples:\nEric Personal,-40.00"
default_occ = "# Examples:\n# 2026-03-15,Dogs,-215.00\n# 2026-05-01,Tax Refund,+5000.00\n# 2026-04-10,Bonus Credit,+300.00"

default_monthly_bills = [
    [1, 'House', 1450.00],
    [4, 'Xfinity', 60.00],
    [5, "Eric's Discover", 181.00],
    [12, 'AES Loan', 106.41],
    [14, "Eric's Student Loan", 244.35],
    [15, 'Consumers', 400.00],
    [18, 'Jeep', 494.24],
    [18, 'Discover', 181.00],
    [20, 'HELOC', 310.00],
    [20, 'Genisys Loan / AC', 196.82],
    [21, 'Car Insurance', 217.88],
    [22, 'Truck', 441.85],
    [22, 'YouTube TV', 72.99],
    [22, 'Wells Fargo', 99.00],
    [26, 'Windows', 309.85],
    [30, 'AT&T', 123.08],
]

general_ws = get_or_create_worksheet(sh, "General", headers=["Initial Balance", "Deposit Amount", "Start Date", "End Date", "Jody First Paydate", "Eric First Paydate"], default_rows=[default_general_row])
texts_ws = get_or_create_worksheet(sh, "Texts", headers=["Every Pay", "Jody Only", "Eric Only", "Occasional"], default_rows=[[default_every, default_jody, default_eric, default_occ]])
bills_ws = get_or_create_worksheet(sh, "MonthlyBills", headers=["Day", "Name", "Amount"], default_rows=default_monthly_bills)

tab_config, tab_forecast = st.tabs(["Configuration", "Forecast"])

with tab_config:
    if st.button("🔄 Load Latest from Sheet"):
        try:
            gen_vals = general_ws.get_all_values()
            if len(gen_vals) >= 2:
                vals = gen_vals[1]
                st.session_state.initial_balance = float(vals[0] or 511.17)
                st.session_state.deposit_amount = float(vals[1] or 1700.00)
                st.session_state.start_date = datetime.strptime(vals[2] or "2026-02-02", "%Y-%m-%d").date()
                st.session_state.end_date = datetime.strptime(vals[3] or "2026-12-31", "%Y-%m-%d").date()
                st.session_state.jody_first = datetime.strptime(vals[4] or "2026-02-05", "%Y-%m-%d").date()
                st.session_state.eric_first = datetime.strptime(vals[5] or "2026-02-13", "%Y-%m-%d").date()

            text_vals = texts_ws.get_all_values()
            if len(text_vals) >= 2:
                row = text_vals[1] + [""] * 4
                st.session_state.add_every_text = row[0]
                st.session_state.add_jody_text = row[1]
                st.session_state.add_eric_text = row[2]
                st.session_state.occ_text = row[3]

            records = bills_ws.get_all_records()
            df_bills = pd.DataFrame(records)
            if not df_bills.empty:
                df_bills["Day"] = pd.to_numeric(df_bills["Day"], errors="coerce")
                df_bills["Amount"] = pd.to_numeric(df_bills["Amount"], errors="coerce")
                df_bills = df_bills.dropna(subset=["Day", "Amount"])
                df_bills["Day"] = df_bills["Day"].astype(int)
            else:
                df_bills = pd.DataFrame(columns=["Day", "Name", "Amount"])
            st.session_state.monthly_bills = df_bills.sort_values(by=["Day", "Name"]).reset_index(drop=True)

            st.success("Loaded from sheet!")
            st.rerun()
        except Exception as load_e:
            st.error(f"Load error: {load_e}")

    st.subheader("General Settings")
    c1, c2 = st.columns(2)
    with c1:
        st.number_input("Initial Balance", step=0.01, key="initial_balance", value=511.17)
        st.date_input("Start Date", key="start_date", value=datetime(2026, 2, 2).date())
        st.date_input("Eric First Paydate", key="eric_first", value=datetime(2026, 2, 13).date())
    with c2:
        st.number_input("Deposit Amount (credited to account for both Eric & Jody every payday)", 
                        step=0.01, key="deposit_amount", value=1700.00)
        st.date_input("End Date", key="end_date", value=datetime(2026, 12, 31).date())
        st.date_input("Jody First Paydate", key="jody_first", value=datetime(2026, 2, 5).date())

    # Monthly Bills with checkbox deletion
    st.subheader("Monthly Bills")

    if "monthly_bills" not in st.session_state:
        st.session_state.monthly_bills = pd.DataFrame(default_monthly_bills, columns=["Day", "Name", "Amount"])

    # Add selection checkbox column
    display_df = st.session_state.monthly_bills.copy()
    display_df["Select"] = False

    column_config = {
        "Select": st.column_config.CheckboxColumn("Select", default=False, width="small"),
        "Day": st.column_config.NumberColumn("Day", min_value=1, max_value=31, required=True),
        "Name": st.column_config.TextColumn("Name", required=True),
        "Amount": st.column_config.NumberColumn("Amount", format="$%.2f", step=0.01),
    }

    # Dynamic height to fit all rows
    row_height = 35
    header_height = 40
    min_height = 150
    max_height = 900
    num_rows = len(display_df)
    calculated_height = min(max(min_height, header_height + num_rows * row_height), max_height)

    edited_df = st.data_editor(
        display_df.sort_values(by=["Day", "Name"]),
        key="monthly_bills_editor",
        num_rows="dynamic",
        column_config=column_config,
        column_order=["Select", "Day", "Name", "Amount"],
        use_container_width=True,
        height=calculated_height,
        hide_index=True,
    )

    # Delete selected rows
    if st.button("🗑️ Delete Selected Rows", type="primary", disabled=not edited_df["Select"].any()):
        to_delete = edited_df[edited_df["Select"]].index
        st.session_state.monthly_bills = st.session_state.monthly_bills.drop(to_delete).reset_index(drop=True)
        st.success(f"Deleted {len(to_delete)} bill(s)")
        st.rerun()

    # Sync edited changes (excluding Select column)
    st.session_state.monthly_bills = edited_df.drop(columns=["Select"], errors="ignore").sort_values(by=["Day", "Name"]).reset_index(drop=True)

    # Monthly totals - centered
    monthly_bills_total = st.session_state.monthly_bills["Amount"].sum()

    every_pay_items = parse_recurring(st.session_state.get("add_every_text", ""))
    jody_pay_items  = parse_recurring(st.session_state.get("add_jody_text", ""))
    eric_pay_items  = parse_recurring(st.session_state.get("add_eric_text", ""))

    recurring_expenses = 0.0
    for items in [every_pay_items, jody_pay_items, eric_pay_items]:
        for _, amt in items:
            if amt < 0:
                recurring_expenses += amt

    total_monthly_bills = monthly_bills_total + recurring_expenses

    core_deposits = float(st.session_state.get("deposit_amount", 1700.00)) * 4
    monthly_deposits_total = core_deposits

    monthly_unspent = monthly_deposits_total - total_monthly_bills

    col_spacer1, col_center, col_spacer2 = st.columns([1, 3, 1])
    with col_center:
        cols_center = st.columns(3)
        with cols_center[0]:
            st.metric("Total Monthly Bills", f"${total_monthly_bills:,.2f}", delta_color="inverse")
        with cols_center[1]:
            st.metric("Total Monthly Deposits", f"${monthly_deposits_total:,.2f}")
        with cols_center[2]:
            delta_color = "normal" if monthly_unspent >= 0 else "inverse"
            st.metric("Total Unspent", f"${monthly_unspent:,.2f}", delta_color=delta_color)

    st.subheader("Recurring Expenses")
    c1, c2 = st.columns(2)
    with c1:
        st.text_area("Recurring Every Payday (Name,Amount per line)", height=250, key="add_every_text", value=default_every)
        st.text_area("Recurring Jody Payday Only (Name,Amount per line)", height=250, key="add_jody_text", value=default_jody)
    with c2:
        st.text_area("Recurring Eric Payday Only (Name,Amount per line)", height=250, key="add_eric_text", value=default_eric)
        st.text_area("Occasional / One-Time (YYYY-MM-DD,Name,Amount per line)", height=250, key="occ_text", value=default_occ)

    if st.button("💾 Save to Sheet"):
        try:
            general_row = [
                st.session_state.initial_balance,
                st.session_state.deposit_amount,
                st.session_state.start_date.strftime("%Y-%m-%d"),
                st.session_state.end_date.strftime("%Y-%m-%d"),
                st.session_state.jody_first.strftime("%Y-%m-%d"),
                st.session_state.eric_first.strftime("%Y-%m-%d"),
            ]
            general_ws.update("A2:F2", [general_row])

            texts_row = [
                st.session_state.get("add_every_text", default_every),
                st.session_state.get("add_jody_text", default_jody),
                st.session_state.get("add_eric_text", default_eric),
                st.session_state.get("occ_text", default_occ),
            ]
            texts_ws.update("A2:D2", [texts_row])

            bills_ws.clear()
            bills_ws.append_row(["Day", "Name", "Amount"])
            for _, row in st.session_state.monthly_bills.iterrows():
                bills_ws.append_row([int(row["Day"]), row["Name"], row["Amount"]])

            st.success("Saved to Google Sheet!")
        except Exception as save_e:
            st.error(f"Save error: {save_e}")

with tab_forecast:
    # Buttons row at the top
    col1, col2 = st.columns([1, 1])
    with col1:
        generate_clicked = st.button("Generate Forecast", type="primary")

    df = None  # Initialize df outside the if block
    if generate_clicked:
        try:
            initial = float(st.session_state.get("initial_balance", 511.17))
            deposit_amt = float(st.session_state.get("deposit_amount", 1700.00))

            start_dt = datetime.combine(st.session_state.get("start_date", datetime(2026, 2, 2).date()), datetime.min.time())
            end_dt   = datetime.combine(st.session_state.get("end_date",   datetime(2026, 12, 31).date()), datetime.min.time())
            jody_dt  = datetime.combine(st.session_state.get("jody_first", datetime(2026, 2, 5).date()),  datetime.min.time())
            eric_dt  = datetime.combine(st.session_state.get("eric_first", datetime(2026, 2, 13).date()), datetime.min.time())

            bills_df = st.session_state.monthly_bills
            monthly_list = [(int(r["Day"]), r["Name"].strip(), float(r["Amount"])) 
                            for _, r in bills_df.iterrows() if r["Name"].strip()]

            occ = st.session_state.get("occ_text", "")
            add_every = parse_recurring(st.session_state.get("add_every_text", ""))
            add_jody  = parse_recurring(st.session_state.get("add_jody_text", ""))
            add_eric  = parse_recurring(st.session_state.get("add_eric_text", ""))

            df = generate_forecast(
                initial, start_dt, end_dt, deposit_amt,
                monthly_list, jody_dt, eric_dt, occ,
                add_every, add_jody, add_eric
            )

            # Highlight ONLY negative BALANCES in red (not Amounts)
            def highlight_negatives(val):
                if isinstance(val, (int, float)) and val < 0:
                    return 'color: red; font-weight: bold;'
                return ''

            styled_df = df.style.format({
                "Amount": "${:.2f}",
                "Balance": "${:.2f}"
            }).map(highlight_negatives, subset=["Balance"])

            st.dataframe(
                styled_df,
                use_container_width=True
            )

            # Summary of dates with negative balance
            negative_dates = df[df["Balance"] < 0][["Date", "Balance"]]
            if not negative_dates.empty:
                st.warning("**Dates with Negative Balance:**")
                for _, row in negative_dates.iterrows():
                    st.markdown(f"- {row['Date']}: **${row['Balance']:.2f}**")
            else:
                st.success("No negative balances in the forecast period.")

            min_bal = df["Balance"].min()
            if min_bal < 0:
                st.warning(f"Overall Lowest Balance: ${min_bal:.2f}")
            else:
                st.info(f"Overall Lowest Balance: ${min_bal:.2f}")

            jody_paydates_calc = []
            date = jody_dt
            while date <= end_dt:
                if date >= start_dt:
                    jody_paydates_calc.append(date)
                date += timedelta(days=14)

            eric_paydates_calc = []
            date = eric_dt
            while date <= end_dt:
                if date >= start_dt:
                    eric_paydates_calc.append(date)
                date += timedelta(days=14)

            all_paydates = sorted(jody_paydates_calc + eric_paydates_calc)
            next_payday = next((pd for pd in all_paydates if pd > start_dt), None)
            if next_payday:
                next_type = "Jody" if next_payday in jody_paydates_calc else "Eric"
                next_str = next_payday.strftime('%Y-%m-%d')
                prev_rows = df[df['Date'] < next_str]
                end_balance = prev_rows['Balance'].iloc[-1] if not prev_rows.empty else initial
                if end_balance < 0:
                    st.error(f"Projected Balance Before {next_type} Deposit ({next_str}): ${end_balance:.2f}")
                else:
                    st.success(f"Projected Balance Before {next_type} Deposit ({next_str}): ${end_balance:.2f}")
            else:
                final_bal = df['Balance'].iloc[-1]
                st.info(f"Final Balance: ${final_bal:.2f}")

            st.info(f"Transactions: {len(df)-1}")

        except Exception as forecast_e:
            st.error(f"Forecast error: {forecast_e}")

    # Download button next to Generate Forecast (only shows after generation)
    if 'df' in locals() and df is not None:
        with col2:
            output = BytesIO()
            with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                df.to_excel(writer, index=False, sheet_name='Forecast')
            output.seek(0)
            st.download_button(
                "📥 Download as Excel",
                data=output,
                file_name=f"forecast_{datetime.today().strftime('%Y-%m-%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )