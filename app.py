from pathlib import Path
from datetime import date
import io
import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(page_title="CashFlow Intelligence", page_icon="C", layout="wide", initial_sidebar_state="expanded")
BASE = Path(__file__).parent
DATA_PATH = BASE / "data" / "SME_CashFlow_Example.xlsx"

# Portfolio design language: charcoal canvas, warm white type, red accent, fine grid lines.
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Barlow+Semi+Condensed:wght@400;500;600;700&display=swap');
:root { --ink:#141414; --paper:#f1f0ec; --muted:#9a9a94; --red:#ff3b2f; --line:rgba(241,240,236,.22); }
html,body,[class*="css"],.stApp {font-family:'Barlow Semi Condensed',Bahnschrift,system-ui,sans-serif;}
.stApp {background:var(--ink); color:var(--paper);}
.block-container {max-width:1480px;padding-top:1.25rem;padding-bottom:3rem;}
header[data-testid="stHeader"] {background:var(--ink);}
section[data-testid="stSidebar"] {background:#101010;border-right:1px solid var(--line);}
section[data-testid="stSidebar"] > div {padding-top:1.3rem;}
h1,h2,h3 {font-weight:700!important;letter-spacing:-.045em!important;color:var(--paper)!important;}
h1 {font-size:clamp(2.7rem,6vw,5.8rem)!important;line-height:.88!important;}
h2 {font-size:clamp(1.7rem,3vw,2.7rem)!important;}
h3 {font-size:1.35rem!important;}
p,li,label,.stCaption {color:var(--paper);}
[data-testid="stMetric"] {background:transparent;border:1px solid var(--line);border-radius:0;padding:16px 18px;min-height:112px;}
[data-testid="stMetricLabel"] {color:var(--muted)!important;text-transform:uppercase;letter-spacing:.08em;font-size:.78rem!important;}
[data-testid="stMetricValue"] {color:var(--paper)!important;font-weight:700;}
[data-testid="stMetricDelta"] {font-size:.85rem;}
.stButton>button,.stDownloadButton>button {border-radius:0;border:1px solid var(--red);background:var(--red);color:white;font-weight:700;}
.stButton>button:hover,.stDownloadButton>button:hover {background:transparent;color:var(--red);border-color:var(--red);}
.stTextInput input,.stNumberInput input,.stDateInput input,.stSelectbox [data-baseweb="select"] {border-radius:0;}
[data-testid="stDataFrame"],.stPlotlyChart {border:1px solid var(--line);}
hr {border-color:var(--line)!important;}
.eyebrow {color:var(--muted);text-transform:uppercase;letter-spacing:.16em;font-size:.78rem;font-weight:600;}
.hero-title {font-size:clamp(3.2rem,9vw,8rem);font-weight:700;letter-spacing:-.07em;line-height:.82;margin:.5rem 0 1rem;}
.hero-title span {color:var(--red);}
.lead {font-size:1.2rem;line-height:1.3;max-width:850px;color:#d4d2cc;}
.rule-card {border:1px solid var(--line);padding:1.15rem 1.2rem;height:100%;background:rgba(255,255,255,.015);}
.rule-card b {font-size:1.12rem;display:block;margin-bottom:.3rem;}
.rule-card p {color:var(--muted);margin:0;font-size:.98rem;}
.section-kicker {border-top:1px solid var(--line);padding-top:.8rem;margin-top:1.8rem;color:var(--muted);font-size:.8rem;letter-spacing:.14em;text-transform:uppercase;}
div[data-testid="stAlert"] {border-radius:0;}
</style>
""", unsafe_allow_html=True)

REQUIRED = ["Date", "Direction", "Category", "Description", "Amount", "Status"]

def sample_workbook_bytes():
    out = io.BytesIO()
    today = pd.Timestamp.today().normalize()
    hist_dates = pd.date_range(end=today-pd.Timedelta(days=1), periods=45, freq="D")
    hist=[]
    for i, d in enumerate(hist_dates):
        hist.append([d, "Inflow", "Customer receipts", "Customer payments received", 1800 + (i%7)*95, "Actual"])
        if i % 2 == 0:
            hist.append([d, "Outflow", "Operating costs", "Operating expenditure", 1050 + (i%5)*70, "Actual"])
    future = [
        [today+pd.Timedelta(days=3),"Inflow","Customer receipts","Invoice INV-1042",6200,"Forecast"],
        [today+pd.Timedelta(days=8),"Inflow","Customer receipts","Project milestone payment",4800,"Forecast"],
        [today+pd.Timedelta(days=12),"Outflow","Supplier payments","Supplier invoice SUP-208",2300,"Forecast"],
        [today+pd.Timedelta(days=17),"Outflow","Payroll","Monthly payroll",7400,"Forecast"],
        [today+pd.Timedelta(days=24),"Inflow","Customer receipts","Invoice INV-1051",5100,"Forecast"],
        [today+pd.Timedelta(days=29),"Outflow","Rent","Office rent",1800,"Forecast"],
        [today+pd.Timedelta(days=36),"Outflow","Supplier payments","Software and services",950,"Forecast"],
        [today+pd.Timedelta(days=43),"Inflow","Customer receipts","Retainer payment",3900,"Forecast"],
        [today+pd.Timedelta(days=50),"Outflow","Tax","Tax instalment",2100,"Forecast"],
        [today+pd.Timedelta(days=58),"Inflow","Customer receipts","Invoice INV-1064",6800,"Forecast"],
        [today+pd.Timedelta(days=65),"Outflow","Payroll","Monthly payroll",7400,"Forecast"],
        [today+pd.Timedelta(days=75),"Outflow","Supplier payments","Supplier invoices",2800,"Forecast"],
    ]
    cash = pd.DataFrame(hist+future, columns=REQUIRED)
    recurring = pd.DataFrame([
        ["Office rent","Outflow","Facilities",1800,"Monthly",today+pd.Timedelta(days=29),None],
        ["Payroll","Outflow","Payroll",7400,"Monthly",today+pd.Timedelta(days=17),None],
        ["Software subscriptions","Outflow","Technology",420,"Monthly",today+pd.Timedelta(days=5),None],
        ["Service retainer","Inflow","Customer receipts",2500,"Monthly",today+pd.Timedelta(days=20),None],
    ], columns=["Item","Direction","Category","Amount","Frequency","Next_Date","End_Date"])
    assumptions = pd.DataFrame({"Parameter":["Business name","Currency","Opening cash","Minimum cash reserve","Forecast start date","Forecast days"],"Value":["Northstar Services Ltd","USD",38500,12000,today.date(),90]})
    with pd.ExcelWriter(out, engine="openpyxl", date_format="yyyy-mm-dd", datetime_format="yyyy-mm-dd") as writer:
        cash.to_excel(writer, sheet_name="Cash_Flow", index=False)
        recurring.to_excel(writer, sheet_name="Recurring", index=False)
        assumptions.to_excel(writer, sheet_name="Assumptions", index=False)
    out.seek(0)
    return out.getvalue()

@st.cache_data(show_spinner=False)
def load_data(raw):
    xls = pd.ExcelFile(io.BytesIO(raw))
    required_sheets = {"Cash_Flow", "Recurring", "Assumptions"}
    missing = required_sheets - set(xls.sheet_names)
    if missing:
        raise ValueError("Missing worksheet(s): " + ", ".join(sorted(missing)))
    cash = pd.read_excel(xls, "Cash_Flow")
    recurring = pd.read_excel(xls, "Recurring")
    assumptions = pd.read_excel(xls, "Assumptions")
    return cash, recurring, assumptions

def get_assumptions(df):
    if not {"Parameter","Value"}.issubset(df.columns):
        raise ValueError("Assumptions sheet must contain Parameter and Value columns.")
    return dict(zip(df["Parameter"].astype(str).str.strip(), df["Value"]))

def build_forecast(cash_df, recurring_df, cfg, inflow_change=0, outflow_change=0, receipt_delay=0):
    cash_df = cash_df.copy()
    missing = set(REQUIRED)-set(cash_df.columns)
    if missing: raise ValueError("Cash_Flow is missing columns: " + ", ".join(sorted(missing)))
    cash_df["Date"] = pd.to_datetime(cash_df["Date"], errors="coerce")
    cash_df["Amount"] = pd.to_numeric(cash_df["Amount"], errors="coerce").fillna(0)
    cash_df["Direction"] = cash_df["Direction"].astype(str).str.strip().str.title()
    cash_df["Status"] = cash_df["Status"].astype(str).str.strip().str.title()
    if not cash_df["Direction"].isin(["Inflow","Outflow"]).all():
        raise ValueError("Direction must be either Inflow or Outflow.")
    start = pd.Timestamp(cfg["start_date"])
    dates = pd.date_range(start, periods=int(cfg["days"]), freq="D")
    end = dates[-1]
    f = pd.DataFrame({"Date":dates,"Cash_Inflows":0.0,"Cash_Outflows":0.0})
    planned = cash_df[(cash_df["Status"].str.lower()=="forecast") & cash_df["Date"].between(start,end)].copy()
    for _, row in planned.iterrows():
        dt = pd.Timestamp(row["Date"])
        if row["Direction"] == "Inflow": dt += pd.Timedelta(days=int(receipt_delay))
        mask = f["Date"].eq(dt)
        if mask.any():
            col = "Cash_Inflows" if row["Direction"] == "Inflow" else "Cash_Outflows"
            f.loc[mask,col] += float(row["Amount"]) * (1+inflow_change if col=="Cash_Inflows" else 1+outflow_change)
    if not recurring_df.empty:
        need = {"Item","Direction","Category","Amount","Frequency","Next_Date"}
        if not need.issubset(recurring_df.columns): raise ValueError("Recurring sheet needs Item, Direction, Category, Amount, Frequency and Next_Date columns.")
        for _, row in recurring_df.iterrows():
            amount = pd.to_numeric(row.get("Amount"),errors="coerce")
            dt = pd.to_datetime(row.get("Next_Date"),errors="coerce")
            if pd.isna(amount) or pd.isna(dt): continue
            freq = str(row.get("Frequency","Monthly")).lower()
            step = pd.Timedelta(days=7) if "week" in freq and "bi" not in freq else (pd.Timedelta(days=14) if "biweekly" in freq else (pd.DateOffset(months=3) if "quarter" in freq else pd.DateOffset(months=1)))
            if dt < start:
                while dt < start: dt = dt + step
            end_dt = pd.to_datetime(row.get("End_Date"),errors="coerce") if "End_Date" in recurring_df.columns else pd.NaT
            while dt <= end and (pd.isna(end_dt) or dt <= end_dt):
                mask=f["Date"].eq(dt)
                if mask.any():
                    col="Cash_Inflows" if str(row["Direction"]).strip().title()=="Inflow" else "Cash_Outflows"
                    f.loc[mask,col] += float(amount) * (1+inflow_change if col=="Cash_Inflows" else 1+outflow_change)
                dt = dt + step
    f["Net_Cash_Flow"] = f["Cash_Inflows"]-f["Cash_Outflows"]
    cash=float(cfg["opening_cash"])
    openings=[]; closings=[]
    for net in f["Net_Cash_Flow"]:
        openings.append(cash); cash += float(net); closings.append(cash)
    f["Opening_Cash"]=openings; f["Closing_Cash"]=closings
    f["Reserve_Gap"]=f["Closing_Cash"]-float(cfg["reserve"])
    f["Status"]=np.where(f["Reserve_Gap"]<0,"Below reserve","Within reserve")
    return f, planned

def money(v, currency):
    return f"{currency} {v:,.0f}"

def export_forecast(forecast, cash, recurring):
    out=io.BytesIO()
    with pd.ExcelWriter(out,engine="openpyxl") as w:
        forecast.to_excel(w,sheet_name="Daily_Forecast",index=False)
        cash.to_excel(w,sheet_name="Source_Cash_Flow",index=False)
        recurring.to_excel(w,sheet_name="Recurring_Items",index=False)
    return out.getvalue()

# Sidebar: data source and controls
with st.sidebar:
    st.markdown('<div class="eyebrow">Workspace / 01</div>',unsafe_allow_html=True)
    st.title("CashFlow\nIntelligence")
    st.caption("SME liquidity planning")
    uploaded=st.file_uploader("Upload your SME workbook (.xlsx)",type=["xlsx"],help="Use the downloadable template. Required sheets: Cash_Flow, Recurring and Assumptions.")
    demo_bytes=sample_workbook_bytes()
    source=uploaded.getvalue() if uploaded else demo_bytes
    try:
        cash_df, recurring_df, assumptions_df=load_data(source)
        amap=get_assumptions(assumptions_df)
    except Exception as exc:
        st.error(f"Workbook issue: {exc}")
        st.stop()
    st.divider()
    st.markdown('<div class="eyebrow">Forecast assumptions</div>',unsafe_allow_html=True)
    currency=str(amap.get("Currency","USD"))
    start_default=pd.to_datetime(amap.get("Forecast start date",date.today()),errors="coerce")
    if pd.isna(start_default): start_default=pd.Timestamp.today()
    opening_default=float(pd.to_numeric(amap.get("Opening cash",0),errors="coerce") or 0)
    reserve_default=float(pd.to_numeric(amap.get("Minimum cash reserve",0),errors="coerce") or 0)
    cfg={
      "start_date":st.date_input("Forecast start date",start_default.date()),
      "days":st.slider("Forecast horizon",30,180,int(pd.to_numeric(amap.get("Forecast days",90),errors="coerce") or 90),15),
      "opening_cash":st.number_input(f"Opening cash ({currency})",min_value=0.0,value=opening_default,step=500.0),
      "reserve":st.number_input(f"Minimum cash reserve ({currency})",min_value=0.0,value=reserve_default,step=500.0),
    }
    st.divider()
    st.markdown('<div class="eyebrow">Scenario adjustments</div>',unsafe_allow_html=True)
    inflow_change=st.slider("Expected receipts change",-50,50,0,5)/100
    outflow_change=st.slider("Expected payments change",-30,50,0,5)/100
    receipt_delay=st.slider("Additional receipt delay (days)",0,30,0,1)

business=str(amap.get("Business name","Your business"))
st.markdown('<div class="eyebrow">Finance / Data / Decision support</div>',unsafe_allow_html=True)
st.markdown('<div class="hero-title">CashFlow<br>Intelligence<span>.</span></div>',unsafe_allow_html=True)
st.markdown(f'<p class="lead">A practical cash visibility and short-term liquidity planning tool for small and medium-sized businesses. <b>{business}</b> is the current workspace.</p>',unsafe_allow_html=True)

with st.expander("Before you start: what information does the app need?",expanded=not bool(uploaded)):
    st.markdown("""
**The forecast is only as useful as the cash dates and amounts you provide.** Upload an Excel workbook containing the following:
""")
    a,b,c=st.columns(3)
    with a: st.markdown('<div class="rule-card"><b>01 / Cash movements</b><p>Dated actual transactions for context and future expected receipts and payments. Each row needs a date, direction, category, description, amount and status.</p></div>',unsafe_allow_html=True)
    with b: st.markdown('<div class="rule-card"><b>02 / Recurring items</b><p>Regular payments or receipts such as payroll, rent, subscriptions, retainers or loan instalments, with amount, frequency and next date.</p></div>',unsafe_allow_html=True)
    with c: st.markdown('<div class="rule-card"><b>03 / Opening position</b><p>Current available cash, minimum cash reserve, currency, business name and forecast start date.</p></div>',unsafe_allow_html=True)
    st.markdown("**Minimum to run a useful forecast:** opening cash plus dated expected inflows and outflows. Recurring items are optional but improve coverage. Historical actuals are useful for context but are not automatically extrapolated into future cash flows.")
    st.download_button("Download SME Excel template + illustrative data",data=demo_bytes,file_name="SME_CashFlow_Template.xlsx",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

try:
    forecast, planned=build_forecast(cash_df,recurring_df,cfg,inflow_change,outflow_change,receipt_delay)
except Exception as exc:
    st.error(f"Could not build forecast: {exc}")
    st.stop()

# Basic data-quality indicators
cash_df["Date"]=pd.to_datetime(cash_df["Date"],errors="coerce")
actual_rows=cash_df[cash_df["Status"].str.lower()=="actual"] if "Status" in cash_df else pd.DataFrame()
forecast_rows=cash_df[cash_df["Status"].str.lower()=="forecast"] if "Status" in cash_df else pd.DataFrame()
min_cash=float(forecast["Closing_Cash"].min()); min_row=forecast.loc[forecast["Closing_Cash"].idxmin()]
ending=float(forecast["Closing_Cash"].iloc[-1]); breaches=forecast[forecast["Closing_Cash"]<cfg["reserve"]]
total_in=float(forecast["Cash_Inflows"].sum()); total_out=float(forecast["Cash_Outflows"].sum())

st.markdown('<div class="section-kicker">01 / Executive view</div>',unsafe_allow_html=True)
st.subheader("Liquidity overview")
st.caption(f"{business} · {cfg['start_date']:%d %b %Y} to {forecast['Date'].iloc[-1]:%d %b %Y} · {currency}")
cols=st.columns(4)
cols[0].metric("Opening cash",money(cfg["opening_cash"],currency))
cols[1].metric("Forecast closing cash",money(ending,currency),delta=money(ending-cfg["opening_cash"],currency))
cols[2].metric("Lowest projected cash",money(min_cash,currency),delta=f"{min_row['Date']:%d %b %Y}",delta_color="inverse")
cols[3].metric("Days below reserve",f"{len(breaches)} days",delta="Liquidity risk" if len(breaches) else "Within threshold",delta_color="inverse" if len(breaches) else "normal")
left,right=st.columns([1.7,1])
with left:
    fig=go.Figure()
    fig.add_trace(go.Scatter(x=forecast.Date,y=forecast.Closing_Cash,mode="lines",name="Closing cash",line=dict(color="#ff3b2f",width=3),fill="tozeroy",fillcolor="rgba(255,59,47,.09)"))
    fig.add_hline(y=cfg["reserve"],line_dash="dot",line_color="#aaa69d",annotation_text="Minimum reserve")
    fig.update_layout(height=390,margin=dict(l=12,r=12,t=25,b=10),paper_bgcolor="#141414",plot_bgcolor="#141414",font=dict(family="Barlow Semi Condensed",color="#f1f0ec"),xaxis=dict(showgrid=False),yaxis=dict(gridcolor="rgba(241,240,236,.12)",title=currency),legend=dict(orientation="h"))
    st.plotly_chart(fig,use_container_width=True)
with right:
    st.markdown("#### Cash movement")
    st.metric("Expected inflows",money(total_in,currency))
    st.metric("Expected outflows",money(total_out,currency))
    st.metric("Net movement",money(total_in-total_out,currency))
    st.metric("Minimum reserve",money(cfg["reserve"],currency))
if len(breaches): st.error(f"Projected cash falls below the reserve on {len(breaches)} day(s). First breach: {breaches.iloc[0]['Date']:%d %b %Y}. Lowest point: {money(min_cash,currency)}.")
else: st.success("No reserve breach is projected in the current forecast.")

st.markdown('<div class="section-kicker">02 / Forecast detail</div>',unsafe_allow_html=True)
with st.expander("Daily cash forecast",expanded=True):
    st.caption("Closing cash = opening cash + expected inflows − expected outflows.")
    st.dataframe(forecast,use_container_width=True,hide_index=True,column_config={c:st.column_config.NumberColumn(c,format=f"{currency} %.2f") for c in forecast.select_dtypes(include="number").columns})
    st.download_button("Download forecast (Excel)",export_forecast(forecast,cash_df,recurring_df),"SME_cashflow_forecast.xlsx","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.download_button("Download forecast (CSV)",forecast.to_csv(index=False).encode(),"SME_daily_cashflow.csv","text/csv")

st.markdown('<div class="section-kicker">03 / Scenario testing</div>',unsafe_allow_html=True)
st.write("Use the sidebar to test how changes in receipts, payments and collection timing affect the cash position. These are deterministic sensitivities, not probability-weighted forecasts.")
sc=go.Figure()
sc.add_trace(go.Scatter(x=forecast.Date,y=forecast.Closing_Cash,mode="lines",name="Scenario cash",line=dict(color="#ff3b2f",width=3)))
sc.add_hline(y=cfg["reserve"],line_dash="dot",line_color="#aaa69d",annotation_text="Minimum reserve")
sc.update_layout(height=320,margin=dict(l=10,r=10,t=20,b=10),paper_bgcolor="#141414",plot_bgcolor="#141414",font=dict(family="Barlow Semi Condensed",color="#f1f0ec"),xaxis=dict(showgrid=False),yaxis=dict(gridcolor="rgba(241,240,236,.12)",title=currency))
st.plotly_chart(sc,use_container_width=True)

st.markdown('<div class="section-kicker">04 / Risk and actions</div>',unsafe_allow_html=True)
if len(breaches):
    st.subheader("Liquidity attention required")
    st.write("Review the timing and certainty of incoming cash before the projected reserve breach. Consider the following management actions:")
    for title,desc in [("Accelerate collections","Confirm invoice status, resolve disputes and agree realistic customer payment dates."),("Rephase discretionary spend","Review non-essential purchases and commitments before cash leaves the business."),("Engage suppliers early","Discuss revised payment timing before due dates, where commercially appropriate."),("Protect the cash buffer","Increase the frequency of cash reviews until the forecast stabilises.")]: st.markdown(f"**{title}.** {desc}")
    st.metric("Reserve shortfall at lowest point",money(max(0,cfg["reserve"]-min_cash),currency))
else:
    st.subheader("No reserve breach in the current case")
    st.write("Continue updating expected receipt and payment dates as customer and supplier information changes.")

st.markdown('<div class="section-kicker">05 / Data quality and methodology</div>',unsafe_allow_html=True)
a,b,c=st.columns(3)
a.metric("Historical actual rows",f"{len(actual_rows):,}")
b.metric("Future dated entries",f"{len(forecast_rows):,}")
c.metric("Recurring schedules",f"{len(recurring_df):,}")
with st.expander("How the model works and what it does not do"):
    st.markdown("""
**Cash roll-forward**  
`Closing cash = Opening cash + cash inflows − cash outflows`

The forecast uses future-dated rows marked `Forecast` in the Cash_Flow sheet and repeats items in the Recurring sheet at their stated frequency. Historical rows marked `Actual` are retained for context and data-quality checks; they are not extrapolated automatically. Expected receipt delays are applied to forecast inflows only.

**Workbook structure**
- `Cash_Flow`: Date, Direction (Inflow/Outflow), Category, Description, Amount, Status (Actual/Forecast).
- `Recurring`: Item, Direction, Category, Amount, Frequency, Next_Date and optional End_Date.
- `Assumptions`: Business name, Currency, Opening cash, Minimum cash reserve, Forecast start date and Forecast days.

**Limitations**  
This is an illustrative decision-support prototype. It does not connect to bank feeds or accounting software, automatically infer missing cash dates, model taxes or financing in detail, or calculate probabilistic forecast ranges. Ensure scheduled items are not duplicated between Cash_Flow and Recurring. Validate all source data and assumptions before using outputs in a business decision.
    """)

st.markdown('<div class="section-kicker"></div>',unsafe_allow_html=True)
st.caption("CASHFLOW INTELLIGENCE / SME LIQUIDITY PROTOTYPE / PYTHON · STREAMLIT · PANDAS · PLOTLY")
