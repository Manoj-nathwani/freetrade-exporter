import sys
import pandas as pd
import re

if sys.version_info < (3, 8):
    sys.exit("Error: Requires Python 3.8+")

TAX_YEAR = "2024/2025"

# Constants
REQUIRED_COLUMNS = ['Timestamp', 'Type', 'Title', 'ISIN', 'Ticker', 'Buy / Sell', 
                   'Quantity', 'Total Amount', 'Stamp Duty', 'FX Fee Amount']
EXCLUDED_TYPES = ['MONTHLY_STATEMENT', 'TOP_UP', 'WITHDRAWAL', 'TAX_CERTIFICATE']
STOCK_TYPES = ['ORDER', 'FREESHARE_ORDER']
INCOME_TYPES = ['DIVIDEND', 'INTEREST_FROM_CASH']
MAX_SHEET_NAME_LENGTH = 31  # Excel limitation
QUANTITY_TOLERANCE = 0.01  # For comparing buy/sell quantities
OVERVIEW_START_ROW = 2  # Row where overview data starts

start_year, end_year = TAX_YEAR.split('/')
tax_year_start = pd.Timestamp(f'{start_year}-04-06', tz='UTC')
tax_year_end = pd.Timestamp(f'{end_year}-04-06', tz='UTC')

print(f"Processing UK tax year {TAX_YEAR}")

def set_auto_width(worksheet, dataframe, max_width=50):
    for col_num, col_name in enumerate(dataframe.columns):
        col_values = [len(str(val)) for val in dataframe[col_name] if pd.notna(val)]
        width = max(len(str(col_name)), max(col_values) if col_values else 0)
        worksheet.set_column(col_num, col_num, min(width + 2, max_width))

df = pd.read_csv('input.csv')

# Check for required columns
missing_columns = [col for col in REQUIRED_COLUMNS if col not in df.columns]
if missing_columns:
    sys.exit(f"Error: Missing required columns: {missing_columns}")

df['Timestamp_parsed'] = pd.to_datetime(df['Timestamp'])

df_filtered = df[
    (df['Timestamp_parsed'] >= tax_year_start) & 
    (df['Timestamp_parsed'] <= tax_year_end)
].sort_values('Timestamp_parsed')

df_filtered = df_filtered[~df_filtered['Type'].isin(EXCLUDED_TYPES)]

filename = f'FreeTrade {TAX_YEAR.replace("/", "-")}.xlsx'
with pd.ExcelWriter(filename, engine='xlsxwriter') as writer:
    workbook = writer.book
    
    stock_orders = df_filtered[df_filtered['Type'].isin(STOCK_TYPES)].copy()
    
    if not stock_orders.empty:
        overview_data = []
        
        for isin in stock_orders['ISIN'].dropna().unique():
            asset_data = stock_orders[stock_orders['ISIN'] == isin]
            
            buys = asset_data[asset_data['Buy / Sell'] == 'BUY']
            sells = asset_data[asset_data['Buy / Sell'] == 'SELL']
            
            total_cost = (buys['Total Amount'].sum() + buys['Stamp Duty'].sum() + 
                         buys['FX Fee Amount'].sum())
            total_proceeds = sells['Total Amount'].sum() - sells['FX Fee Amount'].sum()
            
            buy_qty = buys['Quantity'].sum()
            sell_qty = sells['Quantity'].sum()
            
            if abs(buy_qty - sell_qty) < QUANTITY_TOLERANCE:
                profit_loss = total_proceeds - total_cost
            else:
                profit_loss = None
            
            ticker_values = asset_data['Ticker'].dropna()
            ticker = ticker_values.iloc[0] if len(ticker_values) > 0 else ''
            
            overview_data.append({
                'Asset': asset_data['Title'].iloc[0],
                'Ticker': ticker,
                'Type': 'Stock Trading',
                'Buys': len(buys),
                'Sells': len(sells),
                'Total Cost £': round(total_cost, 2),
                'Total Proceeds £': round(total_proceeds, 2),
                'Income £': 0,
                'Profit/Loss £': round(profit_loss, 2) if profit_loss is not None else ''
            })
        
        # Add income transactions (dividends and interest)
        income_transactions = df_filtered[df_filtered['Type'].isin(INCOME_TYPES)]
        for asset_title in income_transactions['Title'].dropna().unique():
            asset_income = income_transactions[income_transactions['Title'] == asset_title]
            total_income = asset_income['Total Amount'].sum()
            
            # Get ticker if available
            ticker_values = asset_income['Ticker'].dropna()
            ticker = ticker_values.iloc[0] if len(ticker_values) > 0 else ''
            
            # Determine income type
            income_types = asset_income['Type'].unique()
            if 'DIVIDEND' in income_types and 'INTEREST_FROM_CASH' in income_types:
                income_type = 'Dividend + Interest'
            elif 'DIVIDEND' in income_types:
                income_type = 'Dividend'
            else:
                income_type = 'Interest'
            
            overview_data.append({
                'Asset': asset_title,
                'Ticker': ticker,
                'Type': income_type,
                'Buys': 0,
                'Sells': 0,
                'Total Cost £': 0,
                'Total Proceeds £': 0,
                'Income £': round(total_income, 2),
                'Profit/Loss £': ''
            })
        
        overview_df = pd.DataFrame(overview_data).sort_values(['Asset', 'Type'])
        
        total_buys = overview_df['Buys'].sum()
        total_sells = overview_df['Sells'].sum()
        total_cost = overview_df['Total Cost £'].sum()
        total_proceeds = overview_df['Total Proceeds £'].sum()
        total_income = overview_df['Income £'].sum()
        
        pl_values = [val for val in overview_df['Profit/Loss £'] if val != '']
        total_pl = sum(pl_values) if pl_values else 0
        
        total_row = {
            'Asset': 'TOTAL',
            'Ticker': '',
            'Type': '',
            'Buys': total_buys,
            'Sells': total_sells,
            'Total Cost £': round(total_cost, 2),
            'Total Proceeds £': round(total_proceeds, 2),
            'Income £': round(total_income, 2),
            'Profit/Loss £': round(total_pl, 2)
        }
        
        overview_df = pd.concat([overview_df, pd.DataFrame([total_row])], ignore_index=True)
        
        overview_sheet = workbook.add_worksheet('Overview')
        overview_sheet.activate()
        
        overview_df.to_excel(writer, sheet_name='Overview', index=False, startrow=OVERVIEW_START_ROW)
        
        title_format = workbook.add_format({'bold': True, 'font_size': 16, 'align': 'center'})
        title_range = f'A1:{chr(64 + len(overview_df.columns))}1'
        overview_sheet.merge_range(title_range, f'FreeTrade {TAX_YEAR}', title_format)
        
        currency_format = workbook.add_format({'num_format': '£#,##0.00'})
        profit_format = workbook.add_format({'num_format': '£#,##0.00', 'bg_color': '#C6EFCE'})
        loss_format = workbook.add_format({'num_format': '£#,##0.00', 'bg_color': '#FFC7CE'})
        
        total_format = workbook.add_format({'bold': True, 'top': 2, 'bg_color': '#F2F2F2'})
        total_currency_format = workbook.add_format({'bold': True, 'num_format': '£#,##0.00', 'top': 2, 'bg_color': '#F2F2F2'})
        total_profit_format = workbook.add_format({'bold': True, 'num_format': '£#,##0.00', 'top': 2, 'bg_color': '#C6EFCE'})
        total_loss_format = workbook.add_format({'bold': True, 'num_format': '£#,##0.00', 'top': 2, 'bg_color': '#FFC7CE'})
        
        # Get column indices dynamically
        col_indices = {col: idx for idx, col in enumerate(overview_df.columns)}
        
        for row in range(len(overview_df)):
            is_total_row = (row == len(overview_df) - 1)
            
            if is_total_row:
                for col_name, col_idx in col_indices.items():
                    value = overview_df.iloc[row][col_name]
                    if col_name in ['Total Cost £', 'Total Proceeds £', 'Income £']:
                        overview_sheet.write(row + OVERVIEW_START_ROW + 1, col_idx, value, total_currency_format)
                    elif col_name == 'Profit/Loss £':
                        if value > 0:
                            overview_sheet.write(row + OVERVIEW_START_ROW + 1, col_idx, value, total_profit_format)
                        else:
                            overview_sheet.write(row + OVERVIEW_START_ROW + 1, col_idx, value, total_loss_format)
                    else:
                        overview_sheet.write(row + OVERVIEW_START_ROW + 1, col_idx, value, total_format)
            else:
                for col_name, col_idx in col_indices.items():
                    value = overview_df.iloc[row][col_name]
                    if col_name in ['Total Cost £', 'Total Proceeds £', 'Income £']:
                        overview_sheet.write(row + OVERVIEW_START_ROW + 1, col_idx, value, currency_format)
                    elif col_name == 'Profit/Loss £':
                        if value != '' and value != 0:
                            if value > 0:
                                overview_sheet.write(row + OVERVIEW_START_ROW + 1, col_idx, value, profit_format)
                            else:
                                overview_sheet.write(row + OVERVIEW_START_ROW + 1, col_idx, value, loss_format)
                        else:
                            overview_sheet.write(row + OVERVIEW_START_ROW + 1, col_idx, '', currency_format)
        
        note_row = OVERVIEW_START_ROW + len(overview_df) + 2
        note_format = workbook.add_format({'italic': True, 'font_size': 10, 'text_wrap': True})
        note_range = f'A{note_row}:{chr(64 + len(overview_df.columns))}{note_row}'
        overview_sheet.merge_range(note_range, 
                                  'Note: All costs include stamp duty and FX fees. All positions were opened and closed within this tax year.',
                                  note_format)
        
        set_auto_width(overview_sheet, overview_df, max_width=100)
        
        all_data = df_filtered.drop(columns=['Timestamp_parsed'])
        all_data.to_excel(writer, sheet_name='All Data', index=False)
        all_data_sheet = writer.sheets['All Data']
        
        set_auto_width(all_data_sheet, all_data)
        
        for title in df_filtered['Title'].unique():
            title_data = df_filtered[df_filtered['Title'] == title].drop(columns=['Timestamp_parsed'])
            
            sheet_name = re.sub(r'[^\w\s-]', '', title)[:MAX_SHEET_NAME_LENGTH]
            title_data.to_excel(writer, sheet_name=sheet_name, index=False)
            worksheet = writer.sheets[sheet_name]
            
            set_auto_width(worksheet, title_data)

print(f"Export complete! Found {len(df_filtered['Title'].unique())} unique titles in UK {TAX_YEAR} tax year.")
print(f"Total transactions: {len(df_filtered)}")