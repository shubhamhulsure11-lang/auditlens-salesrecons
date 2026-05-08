
import pandas as pd
from utils import parse_date, load_invoice, safe_sum
from excel_writer import create_report_workbook

def run_dineout(client_name, month, invoice_paths, progress_cb, output_dir):
    progress_cb(10)
    frames = []
    for p in invoice_paths:
        try: frames.append(load_invoice(p))
        except: pass
    if not frames: raise ValueError("No valid Dineout invoices found.")
    df = pd.concat(frames, ignore_index=True)
    progress_cb(50)
    HDRS = list(df.columns[:15])
    order_rows = [{h: r.get(h,"") for h in HDRS} for _, r in df.iterrows()]
    summary_rows = [{"Particular":"Total Covers", "TOTAL": len(df)}]
    for h in HDRS[1:]:
        if pd.to_numeric(df[h], errors="coerce").notna().any():
            summary_rows.append({"Particular": h, "TOTAL": round(safe_sum(df[h]), 2)})
    progress_cb(90)
    return create_report_workbook("Dineout", client_name, month, [],
                                  summary_rows, order_rows, HDRS, output_dir)
