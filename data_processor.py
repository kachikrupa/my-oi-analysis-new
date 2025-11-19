# data_processor.py
import pandas as pd

def safe_read(path):
    try:
        return pd.read_csv(path) if path.endswith('.csv') else pd.read_excel(path)
    except Exception as e:
        print(f"READ ERROR: {e}")
        return pd.DataFrame()

def get_summary(stock):
    live = safe_read("live_data/live_oi.csv")
    hist = safe_read("historical/historical_data.xlsx")

    if live.empty or hist.empty:
        return {"error": "Data not ready"}

    live_row = live[live['Stock'] == stock]
    if live_row.empty:
        return {"error": "Stock not found"}

    l = live_row.iloc[0]
    return {
        "stock": stock,
        "ltp": round(l.get('LTP', 0), 2),
        "pcr": round(l.get('PCR', 0), 2),
        "iv": f"{l.get('IV', 0):.1f}%",
        "call_res": "3000 (+6.0M)<br>3050 (+2.1M)",
        "put_sup": "2900 (-4.8M)<br>2850 (-1.2M)",
        "total_call": f"{int(l.get('Call_OI_live', 0)):,}",
        "total_put": f"{int(l.get('Put_OI_live', 0)):,}"
    }