
from pathlib import Path
from datetime import date, timedelta
import io
import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(page_title="CashFlow Intelligence", page_icon="💧", layout="wide")
DATA_PATH = Path(__file__).parent / "data" / "CashFlow_Intelligence_Restaurant_Dataset.xlsx"

# ---------- Data loading ----------
def read_sheet(xls, name):
    df = pd.read_excel(xls, sheet_name=name, header=3)
    df = df.dropna(how="all")
    return df

@st.cache_data(show_spinner=False)
def load_workbook(file_bytes=None):
    source = io.BytesIO(file_bytes) if file_bytes else DATA_PATH
    xls = pd.ExcelFile(source)
    sheets = {name: read_sheet(xls, name) for name in xls.sheet_names}
    return sheets

def clean_num(series, default=0.0):
    return pd.to_numeric(series, errors="coerce").fillna(default)

def as_date(series):
    return pd.to_datetime(series, errors="coerce")

def first_value(df, col, default):
    if col not in df.columns or df.empty:
        return default
    vals = df[col].dropna()
    return vals.iloc[0] if len(vals) else default

def build_model(sheets, settings, sales_shock=0.0, food_shock=0.0, collection_delay=0):
    sales = sheets["Historical_Sales"].copy()
    sales.columns = [str(c).strip() for c in sales.columns]
    sales["Sale_Date"] = as_date(sales["Sale_Date"])
    for c in ["Dine_In_Gross", "Takeaway_Gross", "Delivery_Gross", "Sales_Tax_Collected"]:
        sales[c] = clean_num(sales[c]) if c in sales else 0.0
    sales["Gross"] = sales[["Dine_In_Gross","Takeaway_Gross","Delivery_Gross"]].sum(axis=1)
    sales["Net_Sales"] = sales["Gross"] - sales["Sales_Tax_Collected"]
    sales = sales.dropna(subset=["Sale_Date"]).sort_values("Sale_Date")
    if sales.empty:
        raise ValueError("Historical_Sales contains no usable dates.")

    # Use weekday-specific historical net sales, scaled to the editable baseline.
    weekday_avg = sales.groupby(sales["Sale_Date"].dt.dayofweek)["Net_Sales"].mean().to_dict()
    overall_avg = float(sales["Net_Sales"].mean())
    baseline = float(settings["daily_sales"])
    scale = baseline / overall_avg if overall_avg > 0 else 1.0

    start = pd.Timestamp(settings["start_date"])
    days = int(settings["forecast_days"])
    dates = pd.date_range(start, periods=days, freq="D")
    forecast = pd.DataFrame({"Date": dates})
    forecast["Projected_Net_Sales"] = forecast["Date"].dt.dayofweek.map(
        lambda wd: weekday_avg.get(wd, overall_avg) * scale
    ) * (1 + sales_shock)
    forecast["Dine_In_Sales"] = forecast["Projected_Net_Sales"] * 0.55
    forecast["Takeaway_Sales"] = forecast["Projected_Net_Sales"] * 0.20
    forecast["Delivery_Sales"] = forecast["Projected_Net_Sales"] * 0.25

    # Collection schedule: dine-in is immediate; takeaway/card is delayed; delivery is delayed.
    forecast["Cash_Sales"] = forecast["Dine_In_Sales"]
    forecast["Card_Settlements"] = 0.0
    forecast["Delivery_Payouts"] = 0.0
    for i, row in forecast.iterrows():
        card_date = row["Date"] + pd.offsets.BDay(max(0, int(settings["card_days"]) + collection_delay))
        delivery_date = row["Date"] + pd.Timedelta(days=max(0, int(settings["delivery_days"]) + collection_delay))
        card_idx = forecast.index[forecast["Date"].eq(card_date)]
        delivery_idx = forecast.index[forecast["Date"].eq(delivery_date)]
        card_amount = row["Takeaway_Sales"] * (1 - settings["card_fee"])
        delivery_amount = row["Delivery_Sales"] * (1 - settings["delivery_fee"])
        if len(card_idx):
            forecast.loc[card_idx[0], "Card_Settlements"] += card_amount
        if len(delivery_idx):
            forecast.loc[delivery_idx[0], "Delivery_Payouts"] += delivery_amount

    # Receivables expected in the forecast window.
    ar = sheets["Receivables"].copy()
    ar.columns = [str(c).strip() for c in ar.columns]
    if "Expected_Settlement_Date" in ar:
        ar["Expected_Settlement_Date"] = as_date(ar["Expected_Settlement_Date"])
        ar["Net_Expected_Receipt"] = clean_num(ar.get("Net_Expected_Receipt", pd.Series(dtype=float)))
        if "Gross_Amount" in ar:
            ar["Net_Expected_Receipt"] = ar["Net_Expected_Receipt"].where(
                ar["Net_Expected_Receipt"] > 0,
                clean_num(ar["Gross_Amount"]) * (1 - clean_num(ar.get("Fee_Rate", 0)))
            )
        for _, item in ar.iterrows():
            dt = item.get("Expected_Settlement_Date")
            if pd.notna(dt):
                dt = pd.Timestamp(dt) + pd.Timedelta(days=collection_delay)
                mask = forecast["Date"].eq(dt)
                if mask.any():
                    forecast.loc[mask, "Other_AR_Receipts"] = forecast.loc[mask].get(
                        "Other_AR_Receipts", pd.Series(0, index=forecast.index)
                    ) + float(item.get("Net_Expected_Receipt", 0) or 0)
    if "Other_AR_Receipts" not in forecast:
        forecast["Other_AR_Receipts"] = 0.0

    # AP opening schedule plus recurring expenses. Opening AP and recurring schedules are distinct.
    ap = sheets["Payables"].copy()
    ap.columns = [str(c).strip() for c in ap.columns]
    forecast["Opening_AP_Payments"] = 0.0
    if "Expected_Payment_Date" in ap:
        ap["Expected_Payment_Date"] = as_date(ap["Expected_Payment_Date"])
        ap["Amount_USD"] = clean_num(ap["Amount_USD"])
        for _, item in ap.iterrows():
            dt = item.get("Expected_Payment_Date")
            if pd.notna(dt):
                mask = forecast["Date"].eq(pd.Timestamp(dt))
                if mask.any():
                    forecast.loc[mask, "Opening_AP_Payments"] += float(item["Amount_USD"])

    recurring = sheets["Recurring_Costs"].copy()
    recurring.columns = [str(c).strip() for c in recurring.columns]
    recurring["Amount_USD"] = clean_num(recurring.get("Amount_USD", 0))
    recurring["Next_Payment_Date"] = as_date(recurring.get("Next_Payment_Date", pd.Series(dtype=object)))
    recurring_costs = []
    for _, item in recurring.iterrows():
        amount = float(item.get("Amount_USD", 0)) * (1 + food_shock if "food" in str(item.get("Expense","")).lower() else 1)
        freq = str(item.get("Frequency", "Monthly")).lower()
        dt = item.get("Next_Payment_Date")
        if pd.isna(dt):
            continue
        dt = pd.Timestamp(dt)
        while dt < start:
            dt = dt + (pd.Timedelta(days=14) if "biweekly" in freq else pd.DateOffset(months=1))
        while dt <= dates[-1]:
            recurring_costs.append((dt, str(item.get("Expense","Operating expense")), amount))
            dt = dt + (pd.Timedelta(days=14) if "biweekly" in freq else pd.DateOffset(months=1))

    forecast["Recurring_Payments"] = 0.0
    forecast["Food_Purchases"] = forecast["Projected_Net_Sales"] * settings["food_pct"] * (1 + food_shock)
    # Simplified food purchasing cash timing: 14 calendar days after the related sales.
    forecast["Food_Purchase_Cash"] = 0.0
    for i, row in forecast.iterrows():
        due = row["Date"] + pd.Timedelta(days=14)
        mask = forecast["Date"].eq(due)
        if mask.any():
            forecast.loc[mask, "Food_Purchase_Cash"] += row["Food_Purchases"]
    for dt, label, amount in recurring_costs:
        mask = forecast["Date"].eq(dt)
        if mask.any():
            forecast.loc[mask, "Recurring_Payments"] += amount

    forecast["Total_Inflows"] = forecast[["Cash_Sales","Card_Settlements","Delivery_Payouts","Other_AR_Receipts"]].sum(axis=1)
    forecast["Total_Outflows"] = forecast[["Opening_AP_Payments","Recurring_Payments","Food_Purchase_Cash"]].sum(axis=1)
    forecast["Net_Cash_Flow"] = forecast["Total_Inflows"] - forecast["Total_Outflows"]
    forecast["Opening_Cash"] = np.nan
    forecast["Closing_Cash"] = np.nan
    cash = float(settings["opening_cash"])
    for i in forecast.index:
        forecast.loc[i, "Opening_Cash"] = cash
        cash += float(forecast.loc[i, "Net_Cash_Flow"])
        forecast.loc[i, "Closing_Cash"] = cash
    forecast["Reserve_Gap"] = forecast["Closing_Cash"] - settings["reserve"]
    forecast["Risk"] = np.where(forecast["Reserve_Gap"] < 0, "Below reserve", "Within reserve")
    return forecast, sales, ar, ap, recurring

# ---------- Styling ----------
st.markdown("""
<style>
.block-container {padding-top: 1.7rem; padding-bottom: 3rem; max-width: 1500px;}
[data-testid="stMetric"] {background: #111d2b; border: 1px solid #26384b; padding: 16px 18px; border-radius: 14px;}
[data-testid="stMetricLabel"] {color: #a9bacb;}
[data-testid="stMetricValue"] {color: #f4f7fb;}
section[data-testid="stSidebar"] {background: #0c1724;}
h1,h2,h3 {letter-spacing: -0.03em;}
.small-note {color: #8da1b5; font-size: .85rem;}
</style>
""", unsafe_allow_html=True)

st.title("💧 CashFlow Intelligence")
st.caption("SME liquidity forecasting and financial decision support · Urban Table Restaurant · USD")
with st.sidebar:
    st.header("Workspace")
    uploaded = st.file_uploader("Upload restaurant workbook (.xlsx)", type=["xlsx"])
    st.divider()
    st.subheader("Forecast controls")
    default_sheets = None
    if uploaded:
        sheets = load_workbook(uploaded.getvalue())
    elif DATA_PATH.exists():
        sheets = load_workbook()
    else:
        st.error("Dataset not found. Upload the supplied Excel workbook.")
        st.stop()

    assumptions = sheets["Assumptions"].copy()
    assumptions.columns = [str(c).strip() for c in assumptions.columns]
    amap = dict(zip(assumptions["Parameter"], assumptions["Value"]))
    start_default = pd.to_datetime(amap.get("Forecast start date", date.today())).date()
    opening_default = float(amap.get("Opening cash balance", 12000))
    reserve_default = float(amap.get("Minimum cash reserve", 10000))
    daily_default = float(amap.get("Average daily sales baseline", 3000))
    settings = {
        "start_date": st.date_input("Forecast start date", start_default),
        "forecast_days": st.slider("Forecast horizon (days)", 30, 180, int(amap.get("Forecast days", 90)), 15),
        "opening_cash": st.number_input("Opening cash ($)", min_value=0.0, value=opening_default, step=500.0),
        "reserve": st.number_input("Minimum cash reserve ($)", min_value=0.0, value=reserve_default, step=500.0),
        "daily_sales": st.number_input("Baseline daily net sales ($)", min_value=100.0, value=daily_default, step=100.0),
        "card_days": int(amap.get("Card settlement business days", 2)),
        "delivery_days": int(amap.get("Delivery settlement calendar days", 7)),
        "card_fee": float(amap.get("Card processing fee rate", .025)),
        "delivery_fee": float(amap.get("Delivery platform commission rate", .25)),
        "food_pct": float(amap.get("Food cost as % of sales", .28)),
    }
    st.divider()
    st.caption("Scenario assumptions")
    sales_shock = st.slider("Sales change (%)", -40, 40, 0, 5) / 100
    food_shock = st.slider("Food cost change (%)", -30, 50, 0, 5) / 100
    collection_delay = st.slider("Extra collection delay (days)", 0, 14, 0, 1)

try:
    forecast, sales, ar, ap, recurring = build_model(sheets, settings, sales_shock, food_shock, collection_delay)
except Exception as exc:
    st.error(f"Could not calculate the model: {exc}")
    st.stop()

# ---------- Navigation ----------
pages = ["Overview", "Cash forecast", "Receivables & payables", "Scenario lab", "Risk & recommendations", "Methodology"]
page = st.sidebar.radio("Navigate", pages, label_visibility="collapsed")
total_in = forecast["Total_Inflows"].sum()
total_out = forecast["Total_Outflows"].sum()
min_cash = forecast["Closing_Cash"].min()
min_row = forecast.loc[forecast["Closing_Cash"].idxmin()]
ending_cash = forecast["Closing_Cash"].iloc[-1]
breaches = forecast[forecast["Closing_Cash"] < settings["reserve"]]

def money(v):
    return f"${v:,.0f}"

def download_forecast():
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        forecast.to_excel(writer, sheet_name="Daily_Forecast", index=False)
        sales.to_excel(writer, sheet_name="Historical_Sales", index=False)
        ar.to_excel(writer, sheet_name="Receivables", index=False)
        ap.to_excel(writer, sheet_name="Payables", index=False)
    return out.getvalue()

if page == "Overview":
    st.subheader("Executive dashboard")
    st.caption(f"Forecast: {forecast['Date'].min():%d %b %Y} – {forecast['Date'].max():%d %b %Y}")
    cols = st.columns(4)
    cols[0].metric("Opening cash", money(settings["opening_cash"]))
    cols[1].metric("Forecast ending cash", money(ending_cash), delta=money(ending_cash-settings["opening_cash"]))
    cols[2].metric("Lowest projected cash", money(min_cash), delta=f"{min_row['Date']:%d %b}", delta_color="inverse")
    cols[3].metric("Days below reserve", f"{len(breaches)} days", delta="Reserve risk" if len(breaches) else "No breach", delta_color="inverse" if len(breaches) else "normal")
    left, right = st.columns([1.6,1])
    with left:
        fig = go.Figure()
        fig.add_trace(go.Scatter(x=forecast["Date"], y=forecast["Closing_Cash"], mode="lines", name="Closing cash", line=dict(color="#36c2a2", width=3), fill="tozeroy", fillcolor="rgba(54,194,162,.08)"))
        fig.add_hline(y=settings["reserve"], line_dash="dash", line_color="#e6a23c", annotation_text="Minimum reserve")
        fig.update_layout(height=390, margin=dict(l=10,r=10,t=30,b=10), yaxis_title="USD", xaxis_title="", template="plotly_dark", legend=dict(orientation="h"))
        st.plotly_chart(fig, use_container_width=True)
    with right:
        st.markdown("#### Cash movement")
        st.metric("Total forecast inflows", money(total_in))
        st.metric("Total forecast outflows", money(total_out))
        st.metric("Net cash movement", money(total_in-total_out), delta_color="normal")
        st.metric("Minimum reserve", money(settings["reserve"]))
    st.markdown("#### Liquidity alerts")
    if len(breaches):
        st.error(f"Forecast cash falls below the reserve on {len(breaches)} day(s). First breach: {breaches.iloc[0]['Date']:%d %b %Y}. Lowest point: {money(min_cash)}.")
    else:
        st.success("The forecast remains above the minimum cash reserve throughout the selected horizon.")
    st.dataframe(forecast[["Date","Total_Inflows","Total_Outflows","Net_Cash_Flow","Closing_Cash","Risk"]].style.format({c:"${:,.0f}" for c in ["Total_Inflows","Total_Outflows","Net_Cash_Flow","Closing_Cash"]}), use_container_width=True, hide_index=True)

elif page == "Cash forecast":
    st.subheader("Daily cash-flow forecast")
    st.caption("Closing cash = opening cash + cash inflows − cash outflows.")
    chart = px.area(forecast, x="Date", y="Closing_Cash", template="plotly_dark", title="Daily projected closing cash")
    chart.add_hline(y=settings["reserve"], line_dash="dash", line_color="#e6a23c", annotation_text="Minimum reserve")
    chart.update_layout(height=400, yaxis_title="USD", xaxis_title="")
    st.plotly_chart(chart, use_container_width=True)
    c1,c2,c3 = st.columns(3)
    c1.metric("Cash inflows", money(total_in))
    c2.metric("Cash outflows", money(total_out))
    c3.metric("Net cash flow", money(total_in-total_out))
    st.dataframe(forecast, use_container_width=True, hide_index=True, column_config={
        "Date": st.column_config.DateColumn("Date"),
        **{c: st.column_config.NumberColumn(c, format="$ %.2f") for c in forecast.select_dtypes(include="number").columns}
    })
    st.download_button("⬇ Download forecast (Excel)", download_forecast(), "cashflow_intelligence_forecast.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.download_button("⬇ Download forecast (CSV)", forecast.to_csv(index=False).encode(), "daily_cash_forecast.csv", "text/csv")

elif page == "Receivables & payables":
    st.subheader("Working-capital control")
    a,b = st.columns(2)
    with a:
        st.markdown("#### Accounts receivable")
        ar_view = ar.copy()
        if not ar_view.empty:
            st.dataframe(ar_view, use_container_width=True, hide_index=True)
            st.metric("Expected receivables", money(pd.to_numeric(ar_view.get("Gross_Amount",0), errors="coerce").fillna(0).sum()))
        else: st.info("No receivables loaded.")
    with b:
        st.markdown("#### Accounts payable")
        ap_view = ap.copy()
        if not ap_view.empty:
            st.dataframe(ap_view, use_container_width=True, hide_index=True)
            st.metric("Scheduled payables", money(clean_num(ap_view.get("Amount_USD", pd.Series(dtype=float))).sum()))
        else: st.info("No payables loaded.")
    st.info("Working-capital interpretation: receivables represent cash expected from customers; payables represent cash owed to suppliers and other counterparties. Forecast timing uses expected receipt/payment dates, not simply invoice dates.")

elif page == "Scenario lab":
    st.subheader("Scenario analysis")
    st.write("Use the sidebar controls to stress-test sales, food costs and customer collection timing.")
    st.markdown("#### Scenario results")
    m1,m2,m3,m4 = st.columns(4)
    m1.metric("Sales change", f"{sales_shock:+.0%}")
    m2.metric("Food cost change", f"{food_shock:+.0%}")
    m3.metric("Extra collection delay", f"{collection_delay} days")
    m4.metric("Ending cash", money(ending_cash))
    if len(breaches):
        st.warning(f"Under this scenario, cash breaches the reserve. Minimum cash is {money(min_cash)} on {min_row['Date']:%d %b %Y}.")
    else:
        st.success("Under this scenario, projected cash remains above the reserve.")
    st.markdown("#### Daily scenario path")
    f = px.line(forecast, x="Date", y="Closing_Cash", template="plotly_dark")
    f.add_hline(y=settings["reserve"], line_dash="dash", line_color="#e6a23c")
    f.update_layout(height=350, yaxis_title="USD", xaxis_title="")
    st.plotly_chart(f, use_container_width=True)
    st.caption("Scenario calculations are deterministic sensitivities, not probabilistic forecasts.")

elif page == "Risk & recommendations":
    st.subheader("Liquidity risk and management actions")
    if len(breaches):
        first = breaches.iloc[0]
        st.error(f"Liquidity warning: projected cash first falls below the reserve on {first['Date']:%d %b %Y}.")
        st.markdown("#### Suggested management actions")
        actions = [
            ("Accelerate collections", "Contact customers with outstanding invoices and confirm expected settlement dates."),
            ("Review discretionary spending", "Review marketing and non-essential purchases before committing additional cash."),
            ("Discuss supplier timing", "Contact suppliers before due dates to discuss a payment schedule where commercially appropriate."),
            ("Protect the cash buffer", "Set a daily cash review until the forecast returns above the reserve.")
        ]
        for title, detail in actions:
            st.markdown(f"**{title}.** {detail}")
        st.metric("Reserve shortfall at lowest point", money(max(0, settings["reserve"]-min_cash)))
    else:
        st.success("No reserve breach is projected in the current scenario.")
        st.markdown("Continue monitoring settlement timing, supplier commitments and the forecast as new actuals become available.")
    st.markdown("#### Largest scheduled outflow days")
    top = forecast.nlargest(10, "Total_Outflows")[["Date","Opening_AP_Payments","Recurring_Payments","Food_Purchase_Cash","Total_Outflows"]]
    st.dataframe(top.style.format({c:"${:,.0f}" for c in top.columns if c != "Date"}), use_container_width=True, hide_index=True)

elif page == "Methodology":
    st.subheader("Financial methodology & model limitations")
    st.markdown("""
**Cash-flow equation**

`Closing cash = Opening cash + Total cash inflows − Total cash outflows`

**Revenue is not the same as cash collection.** The model separates sales from the dates on which cash is expected to arrive. Dine-in sales are treated as immediate cash; takeaway/card settlements are delayed by business days; delivery-platform payouts are delayed by calendar days and reduced by the assumed commission.

**Working capital.** Receivables and payables are included using expected settlement/payment dates. The forecast distinguishes contractual due dates from expected cash dates.

**Costs.** Food purchases are estimated as a percentage of projected net sales and paid after a simplified 14-day lag. Recurring costs use their schedule and frequency. Opening AP items are included separately.

**Important limitations**
- This is an illustrative portfolio prototype using synthetic restaurant data, not a live accounting system.
- Tax, payroll taxes, debt principal/interest, refunds, tips, inventory movements and merchant settlement calendars require business-specific configuration.
- Forecasting uses historical weekday averages scaled to a baseline; it does not yet include seasonality, holidays, weather or probabilistic uncertainty.
- The model does not replace professional accounting, treasury or tax advice. Validate all assumptions before using outputs for real decisions.
    """)
    st.markdown("#### Data quality")
    st.write(f"Historical sales rows loaded: **{len(sales)}**")
    st.write(f"Receivables records loaded: **{len(ar)}**")
    st.write(f"Payables records loaded: **{len(ap)}**")
    st.write(f"Recurring cost records loaded: **{len(recurring)}**")

st.divider()
st.caption("CashFlow Intelligence · Portfolio prototype · Synthetic data · Built with Python, Streamlit, pandas and Plotly")
