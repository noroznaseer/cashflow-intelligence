# CashFlow Intelligence — SME prototype

An industry-neutral SME cash-flow planning prototype built with Python, Streamlit, pandas and Plotly.

## Run locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Workbook input

The app accepts an Excel workbook with three worksheets:

- `Cash_Flow`: `Date`, `Direction` (`Inflow` or `Outflow`), `Category`, `Description`, `Amount`, `Status` (`Actual` or `Forecast`). Future-dated forecast rows are included in the projection.
- `Recurring`: `Item`, `Direction`, `Category`, `Amount`, `Frequency`, `Next_Date`, and optional `End_Date`.
- `Assumptions`: `Parameter` and `Value`, including Business name, Currency, Opening cash, Minimum cash reserve, Forecast start date and Forecast days.

Use the in-app download button to obtain the Excel template with illustrative data. The included default workspace is a fictional SME and is not a real company's data.

## Important model behaviour

Historical rows marked `Actual` are retained for context and data-quality checks; they are not extrapolated. Future rows marked `Forecast` and recurring schedules drive the daily cash forecast. Avoid duplicating an item in both forecast transactions and recurring schedules.

This is an educational decision-support prototype, not a production accounting or treasury system. It does not connect to bank feeds, automatically infer missing dates, or provide probabilistic forecasts. Validate all source data and assumptions before using outputs in real decisions.
