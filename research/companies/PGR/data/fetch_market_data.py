import json, yfinance as yf, pandas as pd

OUT = 'research/companies/PGR/data'
peers = ['PGR', 'ALL', 'CB', 'TRV', 'HIG', 'CINF', 'WRB', 'ACGL', 'BRK-B']
rows = []
for sym in peers:
    t = yf.Ticker(sym)
    info = t.info
    hist = t.history(period='5d')
    last_dt = str(hist.index[-1].date()) if len(hist) else None
    last_px = float(hist['Close'].iloc[-1]) if len(hist) else info.get('currentPrice')
    rows.append({
        'ticker': sym,
        'name': info.get('shortName') or info.get('longName'),
        'price_date': last_dt,
        'price': round(last_px, 2) if last_px else None,
        'marketCap_M': round(info.get('marketCap', 0)/1e6, 1) if info.get('marketCap') else None,
        'shares_M': round(info.get('sharesOutstanding', 0)/1e6, 2) if info.get('sharesOutstanding') else None,
        'totalDebt_M': round(info.get('totalDebt', 0)/1e6, 1) if info.get('totalDebt') else None,
        'totalCash_M': round(info.get('totalCash', 0)/1e6, 1) if info.get('totalCash') else None,
        'trailingEPS': info.get('trailingEps'),
        'forwardEPS': info.get('forwardEps'),
        'trailingPE': info.get('trailingPE'),
        'forwardPE': info.get('forwardPE'),
        'bookValue': info.get('bookValue'),
        'priceToBook': info.get('priceToBook'),
        'roe': info.get('returnOnEquity'),
        'beta': info.get('beta'),
        'dividendYield': info.get('dividendYield'),
        'revenue_M': round(info.get('totalRevenue', 0)/1e6, 1) if info.get('totalRevenue') else None,
        'netIncome_M': round(info.get('netIncomeToCommon', 0)/1e6, 1) if info.get('netIncomeToCommon') else None,
        '52wHigh': info.get('fiftyTwoWeekHigh'),
        '52wLow': info.get('fiftyTwoWeekLow'),
    })

with open(f'{OUT}/peer_market_data.json', 'w') as f:
    json.dump(rows, f, indent=2)
print(pd.DataFrame(rows)[['ticker','price','marketCap_M','trailingPE','forwardPE','priceToBook','roe','beta','bookValue']].to_string())

# 10Y Treasury yield
tnx = yf.Ticker('^TNX').history(period='5d')
print("\n10Y Treasury (^TNX) last 5d:")
print(tnx[['Close']])

# PGR & SPY 5Y daily history for stock chart
pgr_h = yf.Ticker('PGR').history(period='5y')
gspc_h = yf.Ticker('^GSPC').history(period='5y')
pgr_h.to_csv(f'{OUT}/pgr_price_history.csv')
gspc_h.to_csv(f'{OUT}/gspc_price_history.csv')
print(f"\nSaved PGR history: {len(pgr_h)} rows ({pgr_h.index[0].date()} to {pgr_h.index[-1].date()})")
