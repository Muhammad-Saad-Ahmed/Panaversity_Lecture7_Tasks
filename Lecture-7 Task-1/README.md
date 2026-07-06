# Wallet Expense Analytics

Automated expense auditing tool that detects duplicate charges and generates interactive financial reports from Excel transaction data.

## Features

- Identifies duplicate transactions (same date, description, and amount)
- Calculates financial leakage from duplicate charges
- Generates interactive HTML dashboard with:
  - KPI metrics (raw expenses, clean expenses, financial leakage)
  - Month-over-month spending trends
  - Category breakdown charts
  - Detailed transaction tables

## Requirements

```bash
pip install pandas numpy openpyxl
```

## Usage

1. Place your transaction data in `Wallet.xlsx` with columns: `Date`, `Description`, `Amount`

2. Update file paths in `app.py` if needed:
```python
INPUT_FILE_PATH = "path/to/Wallet.xlsx"
OUTPUT_HTML_PATH = "path/to/output.html"
```

3. Run the analysis:
```bash
python app.py
```

4. Open `Wallet_Analysis_Report.html` in your browser to view the dashboard

## Output Files

- `Wallet_Analysis_Report.html` - Interactive dashboard with charts and tables
- `Codebase Review.md` - Actionable findings and duplicate charge details

## Example Findings

The tool identifies issues like:
- Duplicate mobile phone bill payments
- Double-charged gas station transactions
- Repeated coffee meeting charges

Each duplicate is flagged with the amount recoverable through dispute or refund.
