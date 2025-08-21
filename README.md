# FreeTrade Transaction Exporter

A simple Python script to process your FreeTrade trading history for UK tax year reporting. Perfect for handing over to your accountant or for your own tax calculations.

## What it does

This script takes your FreeTrade transaction CSV export and creates a neatly formatted Excel file with:

- **Overview sheet**: Summary of all your trades by asset (total costs vs proceeds)
- **All Data sheet**: Complete transaction history for the tax year
- **Individual asset sheets**: Separate tabs for each stock/ETF you traded

The script automatically:
- Filters transactions to UK tax year dates (April 6th to April 5th)
- Excludes irrelevant transactions (monthly statements, top-ups, withdrawals)
- Includes all fees (stamp duty, FX fees) in cost calculations
- Calculates profit/loss for positions opened and closed within the tax year

## How to use

### 1. Export your data from FreeTrade
1. Open the FreeTrade app
2. Go to your account settings
3. Export your transaction history as CSV
4. Save it as `input.csv` in this folder

### 2. Set your tax year
Edit the `TAX_YEAR` variable in `main.py`:
```python
TAX_YEAR = "2024/2025"  # Change this to your desired tax year
```

### 3. Run the script
```bash
python main.py
```

### 4. Get your results
The script creates `FreeTrade 2024-2025.xlsx` with all your processed data ready for your accountant.

## Requirements

- Python 3.8+ (recommended)
- pandas
- xlsxwriter

Install dependencies:
```bash
pip install -r requirements.txt
```

### Python version check
To check your Python version:
```bash
python --version
```

If you have multiple Python versions, you may need to use `python3` instead of `python`.

## Output format

The Excel file includes:
- **Overview**: Trading summary showing total costs and proceeds per asset
- **All Data**: Complete filtered transaction list
- **Individual sheets**: One per asset with all related transactions

All monetary amounts are in GBP and include relevant fees for accurate tax calculations.

## Important Notes

- **Closed positions only**: This script assumes all positions were opened and closed within the same tax year. It's designed for active traders who don't hold positions across tax years.
- Only processes ORDER and FREESHARE_ORDER transaction types
- Automatically handles UK tax year dates (April 6th - April 5th)
- Protects your privacy - input/output files are in .gitignore
- Designed specifically for UK tax reporting requirements

**If you held positions from previous tax years or carry positions into the next tax year, you'll need different calculations for capital gains tax purposes.**

## License

MIT License - feel free to modify for your needs!