
import pandas as pd
from utils import parse_date, load_invoice, safe_sum, week_label, get_week_ranges
from excel_writer import create_report_workbook

SWIGGY_PARTICULARS = [
    ("Gross Order Value",         "gross order value"),
    ("Restaurant Discount",       "restaurant discount"),
    ("Convenience Fee",           "convenience fee"),
    ("Delivery Fee Sharing",      "delivery fee sharing"),
    ("Net Order Value",           "net order value"),
    ("Commission",                "commission"),
    ("GST on Commission",         "gst on commission"),
    ("TDS (194H)",                "tds 194h"),
    ("TCS",                       "tcs"),
    ("Cancellation Charges",      "cancellation charges"),
    ("Other Deductions",          "other deductions"),
    ("Total Deductions",          None),
    ("Cancellation Settlement",   "cancellation settlement"),
    ("Adjustments",               "adjustments"),
    ("Total Additions",           None),
    ("NET PAYOUT",                "payout"),
    ("Settled Amount",            None),
    ("Pending Amount",            None),
]

ORDER_HEADERS = [
    "S.No.", "Order ID", "Order Date", "Restaurant Name", "Order Status",
    "Payment Mode", "Gross Order Value", "Commission", "TDS", "TCS",
    "Net Payout", "Settlement Status", "Settlement Date", "UTR"
]

def _find_col(df, *hints):
    for h in hints:
        for c in df.columns:
            if h.lower() in str(c).lower():
                return c
    return None

def run_swiggy(client_name, month, first_week, last_week,
               invoice_paths, bank_path, progress_cb, output_dir):
    progress_cb(10)
    fw_s = parse_date(first_week[0]); fw_e = parse_date(first_week[1])
    lw_s = parse_date(last_week[0]);  lw_e = parse_date(last_week[1])
    frames = []
    for p in invoice_paths:
        try: frames.append(load_invoice(p))
        except: pass
    if not frames: raise ValueError("No valid Swiggy invoices found.")
    df = pd.concat(frames, ignore_index=True)
    progress_cb(30)
    weeks = get_week_ranges(fw_s, fw_e, lw_s, lw_e)
    bank_df = None
    if bank_path:
        try: bank_df = pd.read_excel(bank_path, header=0)
        except: pass
    progress_cb(50)
    summary_rows = []
    for label, hint in SWIGGY_PARTICULARS:
        row = {"Particular": label}
        week_vals = []
        for (ws_, we_, wl) in weeks:
            wdf = df.copy()
            dc = _find_col(df, "order date", "date")
            if dc:
                wdf[dc] = pd.to_datetime(wdf[dc], errors="coerce")
                wdf = wdf[(wdf[dc].dt.date >= ws_) & (wdf[dc].dt.date <= we_)]
            val = 0
            if hint:
                col = _find_col(wdf, hint)
                if col:
                    if label == "Settled Amount":
                        sc = _find_col(wdf, "settlement status")
                        pc = _find_col(wdf, "payout")
                        if sc and pc:
                            val = safe_sum(wdf.loc[wdf[sc].str.lower().str.strip() == "settled", pc])
                    elif label == "Pending Amount":
                        sc = _find_col(wdf, "settlement status")
                        pc = _find_col(wdf, "payout")
                        if sc and pc:
                            val = safe_sum(wdf.loc[wdf[sc].str.lower().str.strip() == "pending", pc])
                    else:
                        val = safe_sum(wdf[col])
            elif label == "Total Deductions":
                cc = _find_col(wdf, "commission")
                gc = _find_col(wdf, "gst on commission")
                tc = _find_col(wdf, "tds"); tcs = _find_col(wdf, "tcs")
                val = sum(safe_sum(wdf[c]) for c in [cc, gc, tc, tcs] if c)
            elif label == "Total Additions":
                cc = _find_col(wdf, "cancellation settlement")
                ac = _find_col(wdf, "adjustments")
                val = sum(safe_sum(wdf[c]) for c in [cc, ac] if c)
            row[wl] = round(val, 2); week_vals.append(val)
        row["TOTAL"] = round(sum(week_vals), 2)
        summary_rows.append(row)
    progress_cb(70)
    bank_weeks = []
    for (ws_, we_, wl) in weeks:
        sc = _find_col(df, "settlement status"); pc = _find_col(df, "payout")
        dc = _find_col(df, "order date")
        wdf = df.copy()
        if dc:
            wdf[dc] = pd.to_datetime(wdf[dc], errors="coerce")
            wdf = wdf[(wdf[dc].dt.date >= ws_) & (wdf[dc].dt.date <= we_)]
        settled = 0
        if sc and pc:
            settled = round(safe_sum(wdf.loc[wdf[sc].str.lower().str.strip()=="settled", pc]), 2)
        bank_weeks.append((wl, settled, 0, settled, None))
    order_rows = []
    for i, r in df.iterrows():
        order_rows.append({
            "S.No.": i+1,
            "Order ID": r.get(_find_col(df,"order id") or "", ""),
            "Order Date": r.get(_find_col(df,"order date") or "", ""),
            "Restaurant Name": r.get(_find_col(df,"restaurant name","res name") or "", ""),
            "Order Status": r.get(_find_col(df,"order status") or "", ""),
            "Payment Mode": r.get(_find_col(df,"payment mode","mode of payment") or "", ""),
            "Gross Order Value": r.get(_find_col(df,"gross order value") or "", 0),
            "Commission": r.get(_find_col(df,"commission") or "", 0),
            "TDS": r.get(_find_col(df,"tds") or "", 0),
            "TCS": r.get(_find_col(df,"tcs") or "", 0),
            "Net Payout": r.get(_find_col(df,"payout") or "", 0),
            "Settlement Status": r.get(_find_col(df,"settlement status") or "", ""),
            "Settlement Date": r.get(_find_col(df,"settlement date") or "", ""),
            "UTR": r.get(_find_col(df,"utr") or "", ""),
        })
    progress_cb(90)
    return create_report_workbook("Swiggy", client_name, month, bank_weeks,
                                  summary_rows, order_rows, ORDER_HEADERS, output_dir)
