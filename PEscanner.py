from openpyxl import load_workbook
import yfinance as yf
import statistics
import pandas as pd
import time


#Loads tickers
input_file = "tickers.xlsx"
output_file = "pe_ratios.xlsx"

df = pd.read_excel(input_file)
tickers = df["Ticker"].dropna().unique()

results = []

print(f"Processing {len(tickers)} tickers...\n")
#Fetches PE ratios
for ticker in tickers:
    try:
        stock = yf.Ticker(ticker)
        pe_ratio = stock.info.get("trailingPE")

        if isinstance(pe_ratio, (int, float)) and pe_ratio > 0:
            results.append({
                "Ticker": ticker,
                "PE Ratio": round(pe_ratio, 2)
            })
            print(f"{ticker}: PE = {pe_ratio:.2f}")
        else:
            print(f"{ticker}: No valid PE data")

    except Exception as e:
        print(f"{ticker}: ERROR - {e}")

    time.sleep(0.25)

    
#saves to Excel

results_df = pd.DataFrame(results)
results_df.to_excel(output_file, index=False)
print("\nFinished!")
print(f"Valid PE ratios found: {len(results_df)}")
#Reads Excel & stats
workbook = load_workbook(output_file)
sheet = workbook.active
data = []

for row in range(2, sheet.max_row + 1):
    value = sheet[f"B{row}"].value
    if isinstance(value, (int, float)):
        data.append(value)

if len(data) == 0:
    print("No numeric data found.")
else:
    print("\nStatistics:")
    print("Count:", len(data))
    print("Mean:", statistics.mean(data))
    print("Median:", statistics.median(data))
    if len(data) > 1:
        print("Standard Deviation:", statistics.stdev(data))
    else:
        print("Standard Deviation: N/A (only one value)")

input("\nPress any key to continue...")
