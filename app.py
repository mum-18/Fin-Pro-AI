import os, sys
_CURR_DIR = os.path.dirname(os.path.abspath(__file__))
if _CURR_DIR not in sys.path:
    sys.path.insert(0, _CURR_DIR)

from datetime import date, timedelta
from decimal import Decimal
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

import db
import seed_data
import finance_engine as fe
import ai_assistant as ai
import reports

st.set_page_config(
    page_title="FinPro AI — Universal Business Financial Platform",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Initialize DB & seed sample data only on very first launch
db.init_db()
seed_data.seed_sample_data()

CURRENCIES = {
    "PKR": "PKR ",
    "USD": "$",
    "EUR": "€",
    "GBP": "£",
    "AED": "AED ",
    "SAR": "SAR ",
    "INR": "₹",
    "CAD": "C$",
    "AUD": "A$",
}


def fmt_money(val, currency: str) -> str:
    sym = CURRENCIES.get(currency, f"{currency} ")
    if val is None:
        return "Insufficient Data"
    num = float(val)
    if num < 0:
        return f"-{sym}{abs(num):,.2f}"
    return f"{sym}{num:,.2f}"


def inject_theme_css(dark_mode: bool):
    if dark_mode:
        bg, card_bg, text_col, sub_col, border_col = "#0B0F17", "#161B26", "#F1F5F9", "#94A3B8", "#273043"
    else:
        bg, card_bg, text_col, sub_col, border_col = "#F4F7FB", "#FFFFFF", "#0F172A", "#475569", "#E2E8F0"

    st.markdown(f"""
    <style>
        .stApp {{ background-color: {bg}; color: {text_col}; }}
        .kpi-card {{
            background-color: {card_bg};
            border: 1px solid {border_col};
            border-radius: 12px;
            padding: 15px 18px;
            margin-bottom: 12px;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.05);
            transition: transform 0.15s ease;
        }}
        .kpi-blue {{ border-left: 5px solid #2563EB; }}
        .kpi-green {{ border-left: 5px solid #10B981; }}
        .kpi-red {{ border-left: 5px solid #EF4444; }}
        .kpi-amber {{ border-left: 5px solid #F59E0B; }}
        .kpi-title {{ font-size: 0.76rem; font-weight: 700; color: {sub_col}; text-transform: uppercase; letter-spacing: 0.5px; }}
        .kpi-value {{ font-size: 1.35rem; font-weight: 800; color: {text_col}; margin-top: 5px; }}
        .brand-box {{
            background: linear-gradient(135deg, #0F2942 0%, #1D4ED8 100%);
            color: white; padding: 16px; border-radius: 12px; margin-bottom: 14px;
            box-shadow: 0 4px 12px rgba(29, 78, 216, 0.2);
        }}
    </style>
    """, unsafe_allow_html=True)


# -------------------- AUTHENTICATION --------------------
if "user" not in st.session_state:
    st.session_state.user = None

if st.session_state.user is None:
    inject_theme_css(False)
    col1, col2, col3 = st.columns([1, 1.3, 1])
    with col2:
        st.markdown("<div class='brand-box'><h2 style='margin:0;'>📊 FinPro AI</h2><p style='margin:4px 0 0 0;opacity:0.9;'>Universal Business Financial Management & Analytics</p></div>", unsafe_allow_html=True)
        with st.form("login_form"):
            u = st.text_input("Username", value="admin")
            p = st.text_input("Password", type="password", value="admin123")
            submitted = st.form_submit_button("Sign In", use_container_width=True)
            if submitted:
                user_row = db.authenticate_user(u, p)
                if user_row:
                    st.session_state.user = user_row
                    st.rerun()
                else:
                    st.error("Invalid username or password.")
        st.caption("Demo accounts: `admin / admin123` (Admin), `manager / manager123`, `accountant / acc123`, `viewer / view123`")
    st.stop()

user = st.session_state.user
can_edit = user["role"] in ("Admin", "Manager", "Accountant")
is_admin = user["role"] == "Admin"
biz = db.get_business_profile()

# -------------------- SIDEBAR --------------------
with st.sidebar:
    st.markdown(f"<div class='brand-box'><h3 style='margin:0;'>🏢 {biz['name']}</h3><small>Signed in as {user['full_name']} ({user['role']})</small></div>", unsafe_allow_html=True)
    dark_mode = st.toggle("Dark Mode", value=False)
    inject_theme_css(dark_mode)

    currency = st.selectbox("Display Currency", list(CURRENCIES.keys()), index=list(CURRENCIES.keys()).index(biz["currency"]) if biz["currency"] in CURRENCIES else 0)

    pages = [
        "Overview Dashboard",
        "Sales Management",
        "Expense Management",
        "Profit & Loss",
        "Cash Flow",
        "Inventory & Stock",
        "Receivables & Payables",
        "Budgets & Targets",
        "Financial Ratios",
        "Forecasting",
        "Performance Analytics",
        "AI Financial Assistant",
        "Data Import & Reports",
        "Admin & Security",
    ]
    page = st.radio("Navigation", pages)
    if st.button("Sign Out", use_container_width=True):
        st.session_state.user = None
        st.rerun()


# -------------------- 1. OVERVIEW DASHBOARD --------------------
if page == "Overview Dashboard":
    st.title(f"📊 {biz['name']} — Financial Overview")

    if is_admin:
        with st.expander("🏢 Universal Business Setup (Switch to Your Own Business / Start Fresh)"):
            with st.form("quick_start_biz"):
                qb1, qb2, qb3 = st.columns(3)
                q_name = qb1.text_input("Your Business Name", value=biz["name"])
                q_curr = qb2.selectbox("Base Currency", list(CURRENCIES.keys()), index=list(CURRENCIES.keys()).index(biz["currency"]) if biz["currency"] in CURRENCIES else 0)
                q_cash = qb3.number_input("Opening Cash Balance", min_value=0.0, value=0.0)
                if st.form_submit_button("Clear Sample Data & Start Fresh for My Business"):
                    ok, msg = db.reset_business_data(q_name, q_curr, q_cash, user["username"])
                    st.success(msg) if ok else st.error(msg)
                    st.rerun()

    kpis = fe.get_dashboard_kpis()
    kpi_items = [
        ("1. Total Sales (Net)", fmt_money(kpis["total_sales"], currency), "kpi-blue"),
        ("2. Today's Sales", fmt_money(kpis["todays_sales"], currency), "kpi-blue"),
        ("3. Weekly Sales", fmt_money(kpis["weekly_sales"], currency), "kpi-blue"),
        ("4. Monthly Sales", fmt_money(kpis["monthly_sales"], currency), "kpi-blue"),
        ("5. Year-to-Date Sales", fmt_money(kpis["ytd_sales"], currency), "kpi-blue"),
        ("6. Total Expenses", fmt_money(kpis["total_expenses"], currency), "kpi-red"),
        ("7. Gross Profit", fmt_money(kpis["gross_profit"], currency), "kpi-green"),
        ("8. Net Profit", fmt_money(kpis["net_profit"], currency), "kpi-green" if kpis["net_profit"] >= 0 else "kpi-red"),
        ("9. Net Profit Margin", f"{kpis['net_profit_margin']}%" if kpis["net_profit_margin"] is not None else "Insufficient Data", "kpi-green"),
        ("10. Outstanding Receivables", fmt_money(kpis["outstanding_receivables"], currency), "kpi-amber"),
        ("11. Outstanding Payables", fmt_money(kpis["outstanding_payables"], currency), "kpi-amber"),
        ("12. Cash Balance", fmt_money(kpis["cash_balance"], currency), "kpi-green"),
    ]

    for i in range(0, 12, 4):
        cols = st.columns(4)
        for j, (label, val, cls) in enumerate(kpi_items[i:i+4]):
            cols[j].markdown(f"<div class='kpi-card {cls}'><div class='kpi-title'>{label}</div><div class='kpi-value'>{val}</div></div>", unsafe_allow_html=True)

    st.subheader("Interactive Financial Visuals (Last 90 Days)")
    end_d = date.today()
    start_d = end_d - timedelta(days=90)
    s_data = fe.get_sales_summary(start_d, end_d)
    e_data = fe.get_expense_summary(start_d, end_d)
    cf_data = fe.get_cash_flow(start_d, end_d)

    c1, c2 = st.columns(2)
    with c1:
        if not s_data["df"].empty:
            sdf = s_data["df"].copy()
            sdf["total_num"] = sdf["total_amount"].astype(float)
            daily_s = sdf.groupby("sale_date", as_index=False)["total_num"].sum().sort_values("sale_date")
            fig_s = px.line(daily_s, x="sale_date", y="total_num", markers=True, title="Sales Trend", labels={"sale_date": "Date", "total_num": f"Sales ({currency})"})
            st.plotly_chart(fig_s, use_container_width=True)
        else:
            st.info("No sales recorded yet. Go to Sales Management to add your first sale!")
    with c2:
        if not e_data["category_df"].empty:
            fig_e = px.pie(e_data["category_df"], names="Category", values="Amount", hole=0.42, title="Expense Distribution")
            st.plotly_chart(fig_e, use_container_width=True)
        else:
            st.info("No expenses recorded yet.")

    c3, c4 = st.columns(2)
    with c3:
        pnl_m = fe.get_profit_and_loss(*fe.get_period_dates("This Month"))
        prof_df = pd.DataFrame({
            "Metric": ["Net Revenue", "COGS", "Gross Profit", "Operating Expenses", "Net Profit"],
            "Amount": [float(pnl_m["net_revenue"]), float(pnl_m["cogs"]), float(pnl_m["gross_profit"]), float(pnl_m["operating_expenses"]), float(pnl_m["net_profit"])],
        })
        fig_p = px.bar(prof_df, x="Metric", y="Amount", color="Metric", title="This Month Profitability Breakdown")
        st.plotly_chart(fig_p, use_container_width=True)
    with c4:
        if not cf_data["df"].empty:
            cf_df = cf_data["df"].copy()
            cf_df["amt_num"] = cf_df["amount"].astype(float)
            cf_grp = cf_df.groupby(["payment_date", "payment_type"], as_index=False)["amt_num"].sum()
            fig_cf = px.bar(cf_grp, x="payment_date", y="amt_num", color="payment_type", barmode="group", title="Cash Inflows vs Outflows")
            st.plotly_chart(fig_cf, use_container_width=True)


# -------------------- 2. SALES MANAGEMENT --------------------
elif page == "Sales Management":
    st.title("💰 Sales Management")
    period = st.selectbox("Select Period", ["Today", "Yesterday", "This Week", "Last Week", "This Month", "Last Month", "This Quarter", "This Year", "Custom"])
    if period == "Custom":
        cc1, cc2 = st.columns(2)
        s_d = cc1.date_input("Start Date", value=date.today() - timedelta(days=30))
        e_d = cc2.date_input("End Date", value=date.today())
    else:
        s_d, e_d = fe.get_period_dates(period)

    sales_sum = fe.get_sales_summary(s_d, e_d)
    prev_s, prev_e = fe.get_previous_period(s_d, e_d)
    prev_sales = fe.get_sales_summary(prev_s, prev_e)
    growth = fe._pct(sales_sum["net_sales"] - prev_sales["net_sales"], prev_sales["net_sales"]) if prev_sales["net_sales"] > 0 else None

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Gross Sales", fmt_money(sales_sum["gross_sales"], currency))
    m2.metric("Discounts & Returns", fmt_money(sales_sum["discounts"] + sales_sum["returns"], currency))
    m3.metric("Net Sales", fmt_money(sales_sum["net_sales"], currency), delta=f"{growth}%" if growth is not None else None)
    m4.metric("Invoices Count", sales_sum["transaction_count"])

    if can_edit:
        with st.expander("➕ Record New Sale / Sales Return / Delete Entry"):
            tab_s, tab_r, tab_del = st.tabs(["New Sale", "Sales Return", "Delete Sale"])
            prods_df = fe._fetch_df("SELECT id, name, selling_price FROM products ORDER BY name")
            prod_names = prods_df["name"].tolist() if not prods_df.empty else []

            with tab_s:
                with st.form("sale_form"):
                    c1, c2, c3 = st.columns(3)
                    inv_no = c1.text_input("Invoice Number", value=f"INV-{date.today().strftime('%m%d')}-01")
                    cust = c2.text_input("Customer Name")
                    if prod_names:
                        prod = c3.selectbox("Product / Service", prod_names + ["Custom / Other Item"])
                        if prod == "Custom / Other Item":
                            prod = st.text_input("Custom Product / Service Name", value="Custom Item")
                            default_sp = 0.0
                        else:
                            default_sp = float(prods_df[prods_df["name"] == prod]["selling_price"].iloc[0])
                    else:
                        prod = c3.text_input("Product / Service Name", value="Product or Service")
                        default_sp = 0.0
                    qty = c1.number_input("Quantity", min_value=0.01, value=1.0, step=1.0)
                    price = c2.number_input("Selling Price", min_value=0.0, value=default_sp)
                    disc = c3.number_input("Discount", min_value=0.0, value=0.0)
                    tax = c1.number_input("Sales Tax", min_value=0.0, value=0.0)
                    pmeth = c2.selectbox("Payment Method", db.PAYMENT_METHODS)
                    pstat = c3.selectbox("Payment Status", ["Paid", "Partial", "Unpaid"])
                    sdate = c1.date_input("Sale Date", value=date.today())
                    ddate = c2.date_input("Due Date (if Credit)", value=date.today() + timedelta(days=30))
                    paid_now = c3.number_input("Amount Paid Now (if Partial)", min_value=0.0, value=0.0)
                    if st.form_submit_button("Save Sale"):
                        if not cust.strip():
                            st.error("Customer Name is required.")
                        else:
                            ok, msg = db.record_sale(inv_no, cust, prod, qty, price, disc, tax, pmeth, pstat, sdate.isoformat(), ddate.isoformat(), paid_now, None, "", user["username"])
                            if ok:
                                st.success(msg)
                                st.rerun()
                            else:
                                st.error(msg)

            with tab_r:
                with st.form("ret_form"):
                    r_inv = st.text_input("Original Invoice Number")
                    r_prod = st.selectbox("Returned Product", prod_names if prod_names else ["Product"])
                    r_qty = st.number_input("Return Quantity", min_value=0.01, value=1.0)
                    r_amt = st.number_input("Refund Amount", min_value=0.01, value=100.0)
                    r_date = st.date_input("Return Date", value=date.today())
                    r_reason = st.text_input("Reason")
                    if st.form_submit_button("Record Sales Return"):
                        ok, msg = db.record_sales_return(r_inv, r_prod, r_qty, r_amt, r_date.isoformat(), r_reason, user["username"])
                        if ok:
                            st.success(msg)
                            st.rerun()
                        else:
                            st.error(msg)

            with tab_del:
                all_sales_df = fe._fetch_df("SELECT invoice_number, sale_date, customer_name, total_amount FROM sales ORDER BY id DESC")
                if all_sales_df.empty:
                    st.info("No sales to delete.")
                else:
                    opts = [f"{r['invoice_number']} | {r['sale_date']} | {r['customer_name']} ({r['total_amount']})" for _, r in all_sales_df.iterrows()]
                    sel_sale = st.selectbox("Select Sale Invoice to Delete", opts)
                    if st.button("🗑️ Delete Selected Sale", type="secondary"):
                        inv_to_del = sel_sale.split(" | ")[0]
                        ok, msg = db.delete_sale(inv_to_del, user["username"])
                        if ok:
                            st.success(msg)
                            st.rerun()
                        else:
                            st.error(msg)

    if not sales_sum["df"].empty:
        st.dataframe(sales_sum["df"][["sale_date", "invoice_number", "customer_name", "product_name", "quantity", "selling_price", "discount", "total_amount", "payment_method", "payment_status"]], use_container_width=True)


# -------------------- 3. EXPENSE MANAGEMENT --------------------
elif page == "Expense Management":
    st.title("🧾 Expense Management")
    period = st.selectbox("Period", ["Today", "This Week", "This Month", "Last Month", "This Quarter", "This Year", "Custom"])
    if period == "Custom":
        c1, c2 = st.columns(2)
        s_d, e_d = c1.date_input("Start", date.today() - timedelta(days=30)), c2.date_input("End", date.today())
    else:
        s_d, e_d = fe.get_period_dates(period)

    exp_sum = fe.get_expense_summary(s_d, e_d)
    prev_exp = fe.get_expense_summary(*fe.get_previous_period(s_d, e_d))
    exp_g = fe._pct(exp_sum["total_expenses"] - prev_exp["total_expenses"], prev_exp["total_expenses"]) if prev_exp["total_expenses"] > 0 else None

    c1, c2, c3 = st.columns(3)
    c1.metric("Total Expenses", fmt_money(exp_sum["total_expenses"], currency), delta=f"{exp_g}% vs prior" if exp_g is not None else None, delta_color="inverse")
    top_cat = exp_sum["category_df"].iloc[0]["Category"] if not exp_sum["category_df"].empty else "N/A"
    c2.metric("Highest Category", top_cat)
    c3.metric("Expense Entries", exp_sum["transaction_count"])

    if can_edit:
        with st.expander("➕ Record New Expense / Delete Entry"):
            t_add, t_del = st.tabs(["Add Expense", "Delete Expense"])
            with t_add:
                with st.form("exp_form"):
                    e1, e2, e3 = st.columns(3)
                    edate = e1.date_input("Expense Date", value=date.today())
                    vend = e2.text_input("Vendor / Supplier")
                    ecat = e3.selectbox("Category", db.EXPENSE_CATEGORIES)
                    eamt = e1.number_input("Amount", min_value=0.01, value=1000.0)
                    emeth = e2.selectbox("Payment Method", db.PAYMENT_METHODS)
                    estat = e3.selectbox("Payment Status", ["Paid", "Unpaid"])
                    eref = e1.text_input("Invoice / Receipt Ref")
                    edesc = e2.text_input("Description")
                    erec = e3.checkbox("Recurring Expense")
                    receipt = st.file_uploader("Upload Receipt (Optional)", type=["png", "jpg", "jpeg", "pdf"])
                    if st.form_submit_button("Save Expense"):
                        if not vend.strip():
                            st.error("Vendor / Supplier name is required.")
                        else:
                            rec_name = receipt.name if receipt else ""
                            ok, msg = db.record_expense(edate.isoformat(), vend, ecat, eamt, emeth, estat, None, eref, edesc, int(erec), rec_name, user["username"])
                            if ok:
                                st.success(msg)
                                st.rerun()
                            else:
                                st.error(msg)
            with t_del:
                all_exp_df = fe._fetch_df("SELECT id, expense_date, vendor, category, amount FROM expenses ORDER BY id DESC")
                if all_exp_df.empty:
                    st.info("No expenses to delete.")
                else:
                    e_opts = [f"#{r['id']} | {r['expense_date']} | {r['vendor']} | {r['category']} ({r['amount']})" for _, r in all_exp_df.iterrows()]
                    sel_exp = st.selectbox("Select Expense to Delete", e_opts)
                    if st.button("🗑️ Delete Selected Expense"):
                        eid = int(sel_exp.split(" | ")[0].replace("#", ""))
                        ok, msg = db.delete_expense(eid, user["username"])
                        if ok:
                            st.success(msg)
                            st.rerun()
                        else:
                            st.error(msg)

    if not exp_sum["category_df"].empty:
        col_a, col_b = st.columns(2)
        with col_a:
            st.plotly_chart(px.pie(exp_sum["category_df"], names="Category", values="Amount", title="Category Breakdown"), use_container_width=True)
        with col_b:
            st.dataframe(exp_sum["category_df"], use_container_width=True)
    if not exp_sum["df"].empty:
        st.dataframe(exp_sum["df"][["id", "expense_date", "vendor", "category", "amount", "payment_method", "payment_status", "invoice_ref", "description"]], use_container_width=True)


# -------------------- 4. PROFIT & LOSS --------------------
elif page == "Profit & Loss":
    st.title("📈 Profit & Loss Statement")
    p_mode = st.selectbox("Statement Period", ["Today", "This Month", "Last Month", "This Quarter", "This Year", "Custom"])
    if p_mode == "Custom":
        c1, c2 = st.columns(2)
        s_d, e_d = c1.date_input("Start", date.today().replace(day=1)), c2.date_input("End", date.today())
    else:
        s_d, e_d = fe.get_period_dates(p_mode)

    pnl = fe.get_profit_and_loss(s_d, e_d)
    rows = [
        ("Gross Revenue", fmt_money(pnl["gross_revenue"], currency)),
        ("Less: Discounts", fmt_money(pnl["discounts"], currency)),
        ("Less: Sales Returns", fmt_money(pnl["returns"], currency)),
        ("Net Revenue", fmt_money(pnl["net_revenue"], currency)),
        ("Cost of Goods Sold (COGS)", fmt_money(pnl["cogs"], currency)),
        ("Gross Profit", fmt_money(pnl["gross_profit"], currency)),
        ("Gross Profit Margin", f"{pnl['gross_profit_margin']}%" if pnl["gross_profit_margin"] is not None else "Insufficient Data"),
        ("Operating Expenses", fmt_money(pnl["operating_expenses"], currency)),
        ("Operating Profit", fmt_money(pnl["operating_profit"], currency)),
        ("Other Income", fmt_money(pnl["other_income"], currency)),
        ("Finance Costs", fmt_money(pnl["finance_costs"], currency)),
        ("Taxes", fmt_money(pnl["taxes"], currency)),
        ("Net Profit", fmt_money(pnl["net_profit"], currency)),
        ("Net Profit Margin", f"{pnl['net_profit_margin']}%" if pnl["net_profit_margin"] is not None else "Insufficient Data"),
    ]
    st.table(pd.DataFrame(rows, columns=["Line Item", "Amount / %"]))


# -------------------- 5. CASH FLOW --------------------
elif page == "Cash Flow":
    st.title("💵 Cash Flow Management (Cash Basis)")
    st.info("Cash Flow tracks actual money received and paid. Unpaid credit invoices are excluded until cash is collected.")
    p_mode = st.selectbox("Cash Flow Period", ["Today", "This Week", "This Month", "Last Month", "This Quarter", "This Year", "Custom"])
    if p_mode == "Custom":
        c1, c2 = st.columns(2)
        s_d, e_d = c1.date_input("Start", date.today() - timedelta(days=30)), c2.date_input("End", date.today())
    else:
        s_d, e_d = fe.get_period_dates(p_mode)

    cf = fe.get_cash_flow(s_d, e_d)
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Opening Cash Balance", fmt_money(cf["opening_balance"], currency))
    c2.metric("Total Cash Inflows", fmt_money(cf["total_inflows"], currency))
    c3.metric("Total Cash Outflows", fmt_money(cf["total_outflows"], currency))
    c4.metric("Closing Cash Balance", fmt_money(cf["closing_balance"], currency))

    if can_edit:
        with st.expander("➕ Record Other Cash Inflow / Outflow (Loan, Investment, Other Income, Tax)"):
            with st.form("cf_form"):
                f1, f2, f3 = st.columns(3)
                ptype = f1.selectbox("Flow Type", ["INFLOW", "OUTFLOW"])
                pcat = f2.selectbox("Category", ["Other Income", "Loan Received", "Investment", "Loan Repayment", "Tax Payment", "Other"])
                pparty = f3.text_input("Party / Bank Name")
                pamt = f1.number_input("Amount", min_value=0.01, value=5000.0)
                pmeth = f2.selectbox("Method", ["Bank Transfer", "Cash", "Cheque"])
                pdate = f3.date_input("Date", value=date.today())
                pnotes = st.text_input("Notes")
                if st.form_submit_button("Save Cash Flow Entry"):
                    ok, msg = db.record_other_cash_flow(ptype, pcat, pparty, pamt, pmeth, pdate.isoformat(), pnotes, user["username"])
                    if ok:
                        st.success(msg)
                        st.rerun()
                    else:
                        st.error(msg)

    if not cf["df"].empty:
        st.dataframe(cf["df"][["payment_date", "payment_type", "category", "party_name", "amount", "payment_method", "notes"]], use_container_width=True)


# -------------------- 6. INVENTORY & STOCK --------------------
elif page == "Inventory & Stock":
    st.title("📦 Inventory & Stock Management")
    inv = fe.get_inventory_summary()
    c1, c2, c3 = st.columns(3)
    c1.metric("Total Inventory Value", fmt_money(inv["total_inventory_value"], currency))
    c2.metric("Low-Stock Alerts", len(inv["low_stock_alerts"]))
    c3.metric("Out-of-Stock Alerts", len(inv["out_of_stock_alerts"]))

    if inv["out_of_stock_alerts"]:
        st.error(f"Out of Stock: {', '.join(inv['out_of_stock_alerts'])}")
    if inv["low_stock_alerts"]:
        st.warning(f"Low Stock: {', '.join(inv['low_stock_alerts'])}")

    if can_edit:
        with st.expander("➕ Add Product / Stock Movement / Delete Product"):
            t1, t2, t3 = st.tabs(["Add Product", "Stock Movement", "Delete Product"])
            with t1:
                with st.form("prod_form"):
                    p1, p2, p3 = st.columns(3)
                    sku = p1.text_input("SKU / Product Code")
                    pname = p2.text_input("Product / Service Name")
                    pcat = p3.text_input("Category", value="General")
                    pp = p1.number_input("Purchase Price", min_value=0.0, value=1000.0)
                    sp = p2.number_input("Selling Price", min_value=0.0, value=1500.0)
                    ostock = p3.number_input("Opening Stock", min_value=0.0, value=10.0)
                    min_s = p1.number_input("Minimum Stock Level", min_value=0.0, value=5.0)
                    is_srv = p2.checkbox("Is Service (Non-Inventory)")
                    if st.form_submit_button("Add Product"):
                        if not sku.strip() or not pname.strip():
                            st.error("SKU and Product Name are required.")
                        else:
                            ok, msg = db.add_product(sku, pname, pcat, pp, sp, ostock, min_s, int(is_srv), user["username"])
                            if ok:
                                st.success(msg)
                                st.rerun()
                            else:
                                st.error(msg)
            with t2:
                if not inv["df"].empty:
                    with st.form("mov_form"):
                        m_prod = st.selectbox("Product", inv["df"]["Product"].tolist())
                        m_type = st.selectbox("Movement Type", ["PURCHASE", "ADJUSTMENT"])
                        m_qty = st.number_input("Quantity (negative for write-off)", value=5.0)
                        m_cost = st.number_input("Unit Cost", min_value=0.0, value=1000.0)
                        m_date = st.date_input("Date", value=date.today())
                        m_note = st.text_input("Reference / Notes")
                        if st.form_submit_button("Record Stock Movement"):
                            pid = int(inv["df"][inv["df"]["Product"] == m_prod]["ID"].iloc[0])
                            ok, msg = db.record_inventory_movement(pid, m_type, m_qty, m_cost, m_date.isoformat(), "", m_note, user["username"])
                            if ok:
                                st.success(msg)
                                st.rerun()
                            else:
                                st.error(msg)
                else:
                    st.info("Add a product first.")
            with t3:
                if not inv["df"].empty:
                    p_opts = [f"#{r['ID']} | {r['SKU']} - {r['Product']}" for _, r in inv["df"].iterrows()]
                    sel_p = st.selectbox("Select Product to Delete", p_opts)
                    if st.button("🗑️ Delete Selected Product"):
                        pid_del = int(sel_p.split(" | ")[0].replace("#", ""))
                        ok, msg = db.delete_product(pid_del, user["username"])
                        if ok:
                            st.success(msg)
                            st.rerun()
                        else:
                            st.error(msg)
                else:
                    st.info("No products to delete.")

    if not inv["df"].empty:
        st.dataframe(inv["df"], use_container_width=True)


# -------------------- 7. RECEIVABLES & PAYABLES --------------------
elif page == "Receivables & Payables":
    st.title("📑 Accounts Receivable & Payable")
    ar = fe.get_accounts_receivable()
    ap = fe.get_accounts_payable()

    t_ar, t_ap = st.tabs([f"Accounts Receivable ({fmt_money(ar['total_outstanding'], currency)})", f"Accounts Payable ({fmt_money(ap['total_outstanding'], currency)})"])
    with t_ar:
        st.metric("Overdue Receivables", fmt_money(ar["overdue_total"], currency))
        st.table(pd.DataFrame([{"Aging Bucket": k, "Amount": fmt_money(v, currency)} for k, v in ar["buckets"].items()]))
        if not ar["df"].empty:
            st.dataframe(ar["df"], use_container_width=True)
            if can_edit:
                with st.form("ar_pay_form"):
                    inv_sel = st.selectbox("Receive Payment for Invoice", ar["df"]["Invoice #"].tolist())
                    amt_rec = st.number_input("Amount Received", min_value=0.01, value=1000.0)
                    pmeth = st.selectbox("Payment Method", ["Bank Transfer", "Cash", "Cheque", "Card"])
                    pdate = st.date_input("Payment Date", value=date.today())
                    if st.form_submit_button("Record Customer Payment"):
                        ok, msg = db.record_ar_payment(inv_sel, amt_rec, pmeth, pdate.isoformat(), "", user["username"])
                        if ok:
                            st.success(msg)
                            st.rerun()
                        else:
                            st.error(msg)

    with t_ap:
        st.metric("Overdue Payables", fmt_money(ap["overdue_total"], currency))
        st.table(pd.DataFrame([{"Aging Bucket": k, "Amount": fmt_money(v, currency)} for k, v in ap["buckets"].items()]))
        if not ap["df"].empty:
            st.dataframe(ap["df"], use_container_width=True)
            if can_edit:
                with st.form("ap_pay_form"):
                    inv_sel = st.selectbox("Pay Supplier Invoice", ap["df"]["Invoice #"].tolist())
                    amt_paid = st.number_input("Amount Paid", min_value=0.01, value=1000.0)
                    pmeth = st.selectbox("Payment Method", ["Bank Transfer", "Cash", "Cheque"])
                    pdate = st.date_input("Payment Date", value=date.today())
                    if st.form_submit_button("Record Supplier Payment"):
                        ok, msg = db.record_ap_payment(inv_sel, amt_paid, pmeth, pdate.isoformat(), "", user["username"])
                        if ok:
                            st.success(msg)
                            st.rerun()
                        else:
                            st.error(msg)


# -------------------- 8. BUDGETS & TARGETS --------------------
elif page == "Budgets & Targets":
    st.title("🎯 Budgeting & Financial Targets")
    if can_edit:
        with st.expander("➕ Set / Update / Delete Budget"):
            tb1, tb2 = st.tabs(["Set / Update Budget", "Delete Budget"])
            with tb1:
                with st.form("budget_form"):
                    b1, b2, b3 = st.columns(3)
                    ptype = b1.selectbox("Period Type", ["Monthly", "Quarterly", "Annual"])
                    plabel = b2.text_input("Period Label", value=date.today().strftime("%Y-%m"))
                    sdate = b3.date_input("Start Date", value=date.today().replace(day=1))
                    edate = b1.date_input("End Date", value=date.today())
                    starget = b2.number_input("Sales Target", min_value=0.0, value=2000000.0)
                    ebudget = b3.number_input("Total Expense Budget", min_value=0.0, value=1000000.0)
                    sal_b = b1.number_input("Salary Budget", min_value=0.0, value=450000.0)
                    mkt_b = b2.number_input("Marketing Budget", min_value=0.0, value=80000.0)
                    ptarget = b3.number_input("Profit Target", min_value=0.0, value=500000.0)
                    if st.form_submit_button("Save Budget"):
                        ok, msg = db.save_budget(ptype, plabel, sdate.isoformat(), edate.isoformat(), starget, starget, ebudget, sal_b, mkt_b, ebudget, ptarget, user["username"])
                        if ok:
                            st.success(msg)
                            st.rerun()
                        else:
                            st.error(msg)
            with tb2:
                budgets_list = fe.get_budget_comparison()
                if budgets_list:
                    b_del = st.selectbox("Select Budget Period to Delete", [b["period_label"] for b in budgets_list])
                    if st.button("🗑️ Delete Selected Budget"):
                        ok, msg = db.delete_budget(b_del, user["username"])
                        if ok:
                            st.success(msg)
                            st.rerun()
                        else:
                            st.error(msg)
                else:
                    st.info("No budgets to delete.")

    budgets = fe.get_budget_comparison()
    if budgets:
        bdf = pd.DataFrame([
            {
                "Period": b["period_label"],
                "Sales Target": float(b["sales_target"]),
                "Actual Sales": float(b["actual_sales"]),
                "Achievement %": f"{b['sales_achievement_pct']}%" if b["sales_achievement_pct"] is not None else "N/A",
                "Expense Budget": float(b["expense_budget"]),
                "Actual Expense": float(b["actual_expense"]),
                "Over Budget": "⚠️ Yes" if b["over_budget"] else "No",
                "Profit Target": float(b["profit_target"]),
                "Actual Profit": float(b["actual_profit"]),
            }
            for b in budgets
        ])
        st.dataframe(bdf, use_container_width=True)
        fig_b = go.Figure(data=[
            go.Bar(name="Sales Target", x=bdf["Period"], y=bdf["Sales Target"]),
            go.Bar(name="Actual Sales", x=bdf["Period"], y=bdf["Actual Sales"]),
            go.Bar(name="Expense Budget", x=bdf["Period"], y=bdf["Expense Budget"]),
            go.Bar(name="Actual Expense", x=bdf["Period"], y=bdf["Actual Expense"]),
        ])
        fig_b.update_layout(barmode="group", title="Budget vs Actual Comparison")
        st.plotly_chart(fig_b, use_container_width=True)


# -------------------- 9. FINANCIAL RATIOS --------------------
elif page == "Financial Ratios":
    st.title("📐 Business Financial Ratios")
    s_d, e_d = fe.get_period_dates("This Month")
    ratios = fe.get_financial_ratios(s_d, e_d)
    st.dataframe(pd.DataFrame(ratios), use_container_width=True)


# -------------------- 10. FORECASTING --------------------
elif page == "Forecasting":
    st.title("🔮 Financial Forecasting (Statistical Estimates)")
    fc = fe.get_financial_forecast()
    st.warning(fc["note"])
    f1, f2, f3, f4 = st.columns(4)
    f1.metric("Next 7 Days Sales (Est.)", fmt_money(fc["next_7_days_sales"], currency))
    f2.metric("Next 30 Days Sales (Est.)", fmt_money(fc["next_30_days_sales"], currency))
    f3.metric("Next 3 Months Revenue (Est.)", fmt_money(fc["next_3_months_revenue"], currency))
    f4.metric("Next 30 Days Profit (Est.)", fmt_money(fc["next_30_days_expected_profit"], currency))

    fig_fc = go.Figure()
    fig_fc.add_trace(go.Scatter(x=fc["daily_history"]["Date"], y=fc["daily_history"]["Actual Sales"], name="Actual Sales"))
    fig_fc.add_trace(go.Scatter(x=fc["forecast_df"]["Date"], y=fc["forecast_df"]["Projected Sales"], name="Projected Sales (Est.)", line=dict(dash="dash")))
    fig_fc.add_trace(go.Scatter(x=fc["forecast_df"]["Date"], y=fc["forecast_df"]["Projected Expenses"], name="Projected Expenses (Est.)", line=dict(dash="dot")))
    fig_fc.update_layout(title="Actual vs Projected Sales & Expenses")
    st.plotly_chart(fig_fc, use_container_width=True)


# -------------------- 11. PERFORMANCE ANALYTICS --------------------
elif page == "Performance Analytics":
    st.title("🏆 Business Performance Analytics")
    p_choice = st.selectbox("Compare Period", ["This Week", "This Month", "This Quarter"])
    s_d, e_d = fe.get_period_dates(p_choice)
    perf = fe.get_performance_analytics(s_d, e_d)
    st.caption(f"Current: {perf['current_period']} vs Previous: {perf['previous_period']}")
    st.dataframe(pd.DataFrame(perf["metrics"]), use_container_width=True)


# -------------------- 12. AI FINANCIAL ASSISTANT --------------------
elif page == "AI Financial Assistant":
    st.title("🤖 AI Financial Assistant")
    st.caption("Grounded strictly in live SQLite & Python Financial Engine figures.")
    c1, c2, c3 = st.columns(3)
    provider = c1.selectbox("AI Provider", list(ai.PROVIDER_CONFIG.keys()))
    model = c2.selectbox("Model", ai.PROVIDER_CONFIG[provider]["models"])
    api_override = c3.text_input("Optional API Key Override", type="password", help="Leave blank to use Colab Secret / environment variable.")

    quick_qs = [
        "How much did we sell today and this week?",
        "What is our current net profit and why?",
        "What is our biggest expense category and which expenses increased?",
        "Are we meeting our monthly sales targets?",
        "What is our current cash position and outstanding receivables?",
        "What financial improvements should management consider?",
    ]
    selected_q = st.selectbox("Quick Questions", ["Custom Question..."] + quick_qs)
    user_q = st.text_area("Ask your financial question:", value="" if selected_q == "Custom Question..." else selected_q)

    if st.button("Ask AI Financial Assistant", type="primary"):
        if not user_q.strip():
            st.warning("Please enter a question.")
        else:
            with st.spinner(f"Analyzing verified financial records with {provider}..."):
                ok, ans = ai.ask_ai_assistant(user_q, provider, model, currency, api_override)
            if ok:
                st.markdown(ans)
            else:
                st.error(ans)


# -------------------- 13. DATA IMPORT & REPORTS --------------------
elif page == "Data Import & Reports":
    st.title("📤 Reports & Data Import")
    tab_rep, tab_imp = st.tabs(["Download Financial Reports", "Import CSV / Excel"])

    with tab_rep:
        r_type = st.selectbox("Select Report", reports.REPORT_TYPES)
        rc1, rc2 = st.columns(2)
        rs_d = rc1.date_input("Report Start Date", value=date.today().replace(day=1))
        re_d = rc2.date_input("Report End Date", value=date.today())
        col_xl, col_pdf = st.columns(2)
        with col_xl:
            xl_bytes = reports.export_to_excel(r_type, rs_d, re_d, currency)
            st.download_button("📥 Download Excel (.xlsx)", data=xl_bytes, file_name=f"{r_type.replace(' ', '_')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        with col_pdf:
            pdf_bytes = reports.export_to_pdf(r_type, rs_d, re_d, currency)
            st.download_button("📥 Download PDF (.pdf)", data=pdf_bytes, file_name=f"{r_type.replace(' ', '_')}.pdf", mime="application/pdf")

    with tab_imp:
        imp_type = st.selectbox("Import Type", ["Sales", "Expenses", "Products"])
        st.download_button(f"Download {imp_type} CSV Template", data=reports.get_import_template_csv(imp_type), file_name=f"{imp_type.lower()}_template.csv", mime="text/csv")
        uploaded = st.file_uploader("Upload CSV or Excel File", type=["csv", "xlsx"])
        if uploaded and can_edit:
            df_in = pd.read_csv(uploaded) if uploaded.name.endswith(".csv") else pd.read_excel(uploaded)
            st.dataframe(df_in.head(), use_container_width=True)
            if st.button("Validate & Import"):
                cnt, errs = reports.validate_and_import_df(df_in, imp_type, user["username"])
                st.success(f"Imported {cnt} records.")
                for err in errs:
                    st.error(err)


# -------------------- 14. ADMIN & SECURITY --------------------
elif page == "Admin & Security":
    st.title("🔐 Admin, Business Setup & Backup")
    if not is_admin:
        st.warning("Admin role required for business settings and database restore.")
    else:
        with st.form("biz_form"):
            bname = st.text_input("Business Name", value=biz["name"])
            bcurr = st.selectbox("Default Currency", list(CURRENCIES.keys()), index=list(CURRENCIES.keys()).index(biz["currency"]) if biz["currency"] in CURRENCIES else 0)
            bocash = st.number_input("Opening Cash Balance", value=float(db.to_decimal(biz["opening_cash_balance"])))
            baddr = st.text_input("Address", value=biz.get("address", ""))
            if st.form_submit_button("Save Business Profile"):
                db.update_business_profile(bname, bcurr, bocash, baddr, user["username"])
                st.success("Business profile updated.")
                st.rerun()

        st.subheader("Universal Business Data Management")
        col_r1, col_r2 = st.columns(2)
        with col_r1:
            if st.button("🧹 Clear All Data (Start Fresh Business)", type="secondary"):
                ok, msg = db.reset_business_data(biz["name"], biz["currency"], "0.00", user["username"])
                st.success(msg) if ok else st.error(msg)
                st.rerun()
        with col_r2:
            if st.button("🔄 Load Demo Sample Dataset"):
                conn = db.get_connection()
                conn.execute("DELETE FROM audit_logs WHERE action = 'RESET'")
                conn.commit()
                conn.close()
                if seed_data.seed_sample_data():
                    st.success("Sample dataset loaded!")
                    st.rerun()
                else:
                    st.info("Database already contains sales records. Clear data first to reload sample dataset.")

        st.subheader("Database Backup & Restore")
        if st.button("Create Backup Snapshot"):
            bpath = db.backup_database()
            with open(bpath, "rb") as bf:
                st.download_button("Download SQLite Backup (.db)", data=bf.read(), file_name=os.path.basename(bpath))

        rest_file = st.file_uploader("Restore from SQLite Backup (.db)", type=["db"])
        if rest_file and st.button("Restore Database"):
            ok, msg = db.restore_database(rest_file.read())
            if ok:
                st.success(msg)
                st.rerun()
            else:
                st.error(msg)

    st.subheader("Recent Audit Logs")
    logs = fe._fetch_df("SELECT timestamp, username, action, table_name, record_id, details FROM audit_logs ORDER BY id DESC LIMIT 50")
    st.dataframe(logs, use_container_width=True)
