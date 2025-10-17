python - << 'PY'
import pandas as pd
src = r"C:\...\N.A. Tickers for Data Analysis.xlsx"   # or .csv
# Pick the column with tickers (try 'Ticker', 'Symbol', else first column)
df = pd.read_excel(src) if src.lower().endswith(('.xlsx','.xls')) else pd.read_csv(src)
col = next((c for c in df.columns if str(c).strip().lower() in ('ticker','symbol')), df.columns[0])
tickers = (df[col].astype(str).str.strip().str.upper())
tickers = tickers[tickers.ne("") & tickers.ne("NAN")].drop_duplicates()
out = r"C:\...\TICKERS.txt"
tickers.to_csv(out, index=False, header=False)
print("Wrote:", out, "rows:", len(tickers))
PY
# Example usage for edgar_10k_vendors_2024_IPO.py:
# After running this script, use the output file as input for the SEC vendor tool:
#   python edgar_10k_vendors_2024_IPO.py --input-file "C:\...\TICKERS.txt"
#
# This will analyze the tickers in your exported file for IPO/annual SEC filing vendors.

