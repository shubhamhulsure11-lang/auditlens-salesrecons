
import pandas as pd
from datetime import datetime, timedelta

def parse_date(s):
    if not s: return None
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y"):
        try: return datetime.strptime(s, fmt).date()
        except: pass
    return None

def load_invoice(path):
    xl = pd.ExcelFile(path)
    for name in ["Order Level", "Order level breakup", xl.sheet_names[0]]:
        if name in xl.sheet_names:
            df = xl.parse(name, header=None)
            for i, row in df.iterrows():
                vals = [str(v).strip().lower() for v in row if pd.notna(v)]
                if any("order id" in v or "order date" in v for v in vals):
                    df.columns = df.iloc[i]
                    df = df.iloc[i+1:].reset_index(drop=True)
                    df.columns = [str(c).strip() for c in df.columns]
                    return df
            df = xl.parse(name)
            df.columns = [str(c).strip() for c in df.columns]
            return df
    return pd.DataFrame()

def safe_sum(series):
    return pd.to_numeric(series, errors="coerce").fillna(0).sum()

def week_label(start, end):
    if not start or not end: return ""
    return f"{start.strftime('%d %b')} - {end.strftime('%d %b %Y')}"

def get_week_ranges(first_start, first_end, last_start, last_end):
    weeks, cursor = [], first_start
    while cursor <= last_end:
        wk_end = min(cursor + timedelta(days=6), last_end)
        weeks.append((cursor, wk_end, week_label(cursor, wk_end)))
        cursor = wk_end + timedelta(days=1)
    return weeks
