# CashFlow Intelligence

**An SME cash-flow forecasting and decision-support prototype** built around a fictional US restaurant company, Urban Table Restaurant.

## What it demonstrates

- Daily 90-day cash forecasting
- Separation of sales from expected cash collections
- Card and delivery settlement timing assumptions
- Accounts receivable and payable visibility
- Recurring expense schedules
- Minimum cash reserve alerts
- Scenario analysis for sales, food costs and collection delays
- CSV and Excel forecast exports
- Financial methodology and model limitations

## Tech stack

Python · Streamlit · pandas · NumPy · Plotly · openpyxl

## Run locally

1. Install Python 3.10 or later.
2. Open a terminal in this project folder.
3. Install dependencies:

   ```bash
   python -m pip install -r requirements.txt
   ```

4. Start the app:

   ```bash
   python -m streamlit run app.py
   ```

5. Open the local URL printed in the terminal (usually `http://localhost:8501`).

On Windows, `py -m pip install -r requirements.txt` and `py -m streamlit run app.py` are also valid.

## Deploy

The simplest free portfolio deployment path is Streamlit Community Cloud:

1. Create a GitHub repository and upload the project files.
2. Visit https://share.streamlit.io/ and sign in with GitHub.
3. Select the repository, branch `main`, and main file `app.py`.
4. Deploy. The app uses the workbook stored in `data/` by default.
5. Add the public app URL to your portfolio and CV.

## Data

The included Excel workbook contains synthetic data only. It is not connected to a real restaurant, bank, payment processor or accounting platform.

## Model design

The daily cash balance follows:

`Closing cash = Opening cash + cash inflows - cash outflows`

Projected sales use historical weekday averages scaled to an editable daily baseline. Dine-in sales are treated as immediate cash; takeaway/card and delivery receipts are delayed based on assumptions. Opening receivables, payables and recurring expenses are scheduled using expected cash dates.

## Limitations and responsible use

This is an educational portfolio prototype, not a production treasury system or accounting application. The model uses simplified assumptions and does not fully model taxes, tips, refunds, inventory, debt amortisation, seasonality, uncertainty, or every payment processor's settlement rules. Validate data and assumptions before using any output for business decisions.
