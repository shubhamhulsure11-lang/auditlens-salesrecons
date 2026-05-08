
import pandas as pd
from utils import parse_date, load_invoice, safe_sum, week_label, get_week_ranges
from excel_writer import create_report_workbook

def _find_col(df, *hints):
    for h in hints:
        for c in df.columns:
            if h.lower() in str(c).lower(): return c
    return None

def run_zomato_pay(client_name, month, first_week, last_week,
                   invoice_paths, progress_cb, output_dir):
    progress_cb(10)
    fw_s = parse_date(first_week[0]); fw_e = parse_date(first_week[1])
    lw_s = parse_date(last_week[0]);  lw_e = parse_date(last_week[1])
    frames = []
    for p in invoice_paths:
        try: frames.append(load_invoice(p))
        except: pass
    if not frames: raise ValueError("No valid Zomato Pay invoices found.")
    df = pd.concat(frames, ignore_index=True)
    weeks = get_week_ranges(fw_s, fw_e, lw_s, lw_e)
    progress_cb(50)
    HDRS = list(df.columns[:12])
    summary_rows = []
    for h in HDRS[1:]:
        if pd.to_numeric(df[h], errors="coerce").notna().any():
            row = {"Particular": h}
            for (ws_, we_, wl) in weeks:
                dc = _find_col(df, "date","order date")
                wdf = df.copy()
                if dc:
                    wdf[dc] = pd.to_datetime(wdf[dc], errors="coerce")
                    wdf = wdf[(wdf[dc].dt.date >= ws_) & (wdf[dc].dt.date <= we_)]
                row[wl] = round(safe_sum(wdf[h]), 2)
            row["TOTAL"] = round(safe_sum(df[h]), 2)
            summary_rows.append(row)
    order_rows = [{h: r.get(h,"") for h in HDRS} for _, r in df.iterrows()]
    progress_cb(90)
    return create_report_workbook("ZomatoPay", client_name, month, [],
                                  summary_rows, order_rows, HDRS, output_dir)
