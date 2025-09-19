import pandas as pd
from datetime import datetime
from openpyxl.utils import get_column_letter

EXCEL_FILE = '/mnt/c/Users/hzbyu/OneDrive/Desktop/ASX Stock Tracking/cgt_tracker.xlsx'

def load_transactions(file_path):
    try:
        df = pd.read_excel(file_path, sheet_name='Transactions')
    except FileNotFoundError:
        print(f"❌ File '{file_path}' not found.")
        return None
    except Exception as e:
        print(f"❌ Error loading transaction data: {str(e)}")
        return None

    if df.empty:
        print("⚠️ 'Transactions' sheet is empty. Please enter BUY/SELL records first. [Date,Type(BUY or SELL),Ticker,Quantity,Price,BrokerFee")
        return None

    if df[df['Type'] == 'BUY'].empty:
        print("❌ No BUY transactions found. FIFO calculation cannot proceed.")
        return None

    df['Date'] = pd.to_datetime(df['Date'], dayfirst=True, errors='coerce')
    df.dropna(subset=['Date'], inplace=True)
    df.sort_values(by='Date', inplace=True)
    return df

def fifo_cgt(df):
    holdings = []
    cgt_records = []

    for _, row in df.iterrows():
        if row['Type'] == 'BUY':
            holdings.append({
                'Ticker': row['Ticker'],
                'Buy Date': row['Date'],
                'Quantity': row['Quantity'],
                'Buy Price': row['Price'],
                'BrokerFee': row['BrokerFee']
            })
        elif row['Type'] == 'SELL':
            qty_to_sell = row['Quantity']
            sell_price = row['Price']
            sell_date = row['Date']
            ticker = row['Ticker']
            broker_fee = row['BrokerFee']

            matching_lots = [lot for lot in holdings if lot['Ticker'] == ticker and lot['Quantity'] > 0]
            if not matching_lots:
                print(f"⚠️ Skipping SELL: No BUY records for '{ticker}'.")
                continue

            while qty_to_sell > 0:
                matched = False
                for lot in matching_lots:
                    if lot['Quantity'] == 0:
                        continue

                    matched = True
                    use_qty = min(qty_to_sell, lot['Quantity'])
                    adj_buy_price = lot['Buy Price'] + (lot['BrokerFee'] / lot['Quantity'])
                    cost_base = use_qty * adj_buy_price
                    proceeds = use_qty * sell_price - broker_fee
                    gain = proceeds - cost_base
                    days_held = (sell_date - lot['Buy Date']).days
                    eligible_discount = days_held >= 365
                    taxable = gain * 0.5 if eligible_discount else gain

                    cgt_records.append({
                        'Date': sell_date.date(),
                        'Ticker': ticker,
                        'Qty Sold': use_qty,
                        'Sale Price': round(proceeds, 2),
                        'Cost Base': round(cost_base, 2),
                        'Capital Gain': round(gain, 2),
                        'Held >12mo': 'Yes' if eligible_discount else 'No',
                        'CGT Discount': '50%' if eligible_discount else '0%',
                        'Taxable Gain': round(taxable, 2),
                        'Buy Price': round(lot['Buy Price'], 2),
                        'Buy Fee': round(lot['BrokerFee'], 2),
                        'Adj. Buy Price': round(adj_buy_price, 2)
                    })

                    lot['Quantity'] -= use_qty
                    qty_to_sell -= use_qty
                    break

                if not matched:
                    print(f"⚠️ Unmatched SELL quantity for '{ticker}'. Remaining not processed.")
                    break

    remaining = []
    today = datetime.today()
    for lot in holdings:
        if lot['Quantity'] > 0:
            days_held = (today - lot['Buy Date']).days
            remaining.append({
                'Ticker': lot['Ticker'],
                'Buy Date': lot['Buy Date'].date(),
                'Quantity Remaining': lot['Quantity'],
                'Buy Price': lot['Buy Price'],
                'Days Held': days_held,
                'CGT Discount Eligible': 'Yes' if days_held >= 365 else 'No'
            })

    return pd.DataFrame(remaining), pd.DataFrame(cgt_records)

def summarize_by_fy(cgt_df):
    if cgt_df.empty:
        return pd.DataFrame(columns=['Financial Year', 'Total Gain', 'CGT Discount', 'Taxable Gain'])

    cgt_df['Date'] = pd.to_datetime(cgt_df['Date'])
    cgt_df['FY'] = cgt_df['Date'].apply(lambda d: f"FY{d.year + 1}" if d.month >= 7 else f"FY{d.year}")
    summary = cgt_df.groupby('FY').agg({
        'Capital Gain': 'sum',
        'Taxable Gain': 'sum'
    }).reset_index()
    summary['CGT Discount'] = summary['Capital Gain'] - summary['Taxable Gain']
    return summary.rename(columns={'FY': 'Financial Year'})

def summarize_by_ticker(cgt_df):
    if cgt_df.empty:
        return pd.DataFrame(columns=['Ticker', 'Total Qty Sold', 'Total Gain', 'Taxable Gain'])

    summary = cgt_df.groupby('Ticker').agg({
        'Qty Sold': 'sum',
        'Capital Gain': 'sum',
        'Taxable Gain': 'sum'
    }).reset_index()
    return summary.rename(columns={'Qty Sold': 'Total Qty Sold', 'Capital Gain': 'Total Gain'})

def autosize_columns(ws, dataframe):
    from openpyxl.utils import get_column_letter
    for i, col in enumerate(dataframe.columns, 1):
        max_length = max(dataframe[col].astype(str).map(len).max(), len(str(col)))
        ws.column_dimensions[get_column_letter(i)].width = max_length + 2

def update_excel(file_path, holdings_df, cgt_df, summary_df, ticker_summary_df):
    from openpyxl import load_workbook
    try:
        with pd.ExcelWriter(file_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            holdings_df.to_excel(writer, sheet_name='Holdings', index=False)
            cgt_df.to_excel(writer, sheet_name='CGT_Report', index=False)
            summary_df.to_excel(writer, sheet_name='FY_Summary', index=False)
            ticker_summary_df.to_excel(writer, sheet_name='Ticker_Summary', index=False)

            for sheet_name, df in {
                'Holdings': holdings_df,
                'CGT_Report': cgt_df,
                'FY_Summary': summary_df,
                'Ticker_Summary': ticker_summary_df
            }.items():
                ws = writer.book[sheet_name]
                autosize_columns(ws, df)
    except PermissionError:
        print("❌ Excel file is open. Please close it and try again.")
    except Exception as e:
        print(f"❌ Error updating Excel file: {str(e)}")

def main():
    df = load_transactions(EXCEL_FILE)
    if df is None:
        return

    holdings_df, cgt_df = fifo_cgt(df)
    summary_df = summarize_by_fy(cgt_df)
    ticker_summary_df = summarize_by_ticker(cgt_df)
    update_excel(EXCEL_FILE, holdings_df, cgt_df, summary_df, ticker_summary_df)
    print("✅ CGT tracking report updated successfully.")

if __name__ == '__main__':
    main()


