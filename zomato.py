
import pandas as pd
import numpy as np
from datetime import datetime, timedelta
from utils import parse_date, load_invoice, filter_by_week, safe_sum, week_label, get_week_ranges
from excel_writer import create_report_workbook

SUMMARY_PARTICULARS = [
    ("Subtotal / Items Total",          "Subtotal items total"),
    ("Packaging Charge",                "Packaging charge"),
    ("Delivery Charge (Self Logistics)","Delivery charge for restaurants on self logistics"),
    ("Restaurant Discount (Promo)",     "Restaurant discount Promo"),
    ("Restaurant Discount (BOGO/Gold)", "Restaurant discount BOGO"),
    ("Gross Order Value",               None),           # calculated
    ("Total GST Collected",             "Total GST collected from customers"),
    ("Net Order Value",                 "Net order value"),
    ("Base Service Fee",                "Base service fee"),
    ("Long Distance Fee",               "Long distance enablement fee"),
    ("Payment Mechanism Fee",           "Payment mechanism fee"),
    ("Total Service + Platform Fee",    None),
    ("Tax on Service Fee",              "Taxes on service fee payment mechanism fee"),
    ("TCS (IGST)",                      "Tax collected at source"),
    ("TDS 194O",                        "TDS 194O amount"),
    ("GST Paid by Zomato (Sec 95)",     "GST paid by Zomato on behalf of restaurant"),
    ("Other Order-Level Deductions",    "Other order-level deductions"),
    ("Total Deductions",                None),
    ("Cancellation Refund",             "cancellation refund"),
    ("Tip for Kitchen Staff",           "Tip for kitchen staff"),
    ("TDS 194H / Other Additions",      "TDS 194 H"),
    ("Total Additions",                 None),
    ("NET PAYOUT",                      "Order level Payout"),
    ("Settled Amount",                  "Settlement status"),
    ("Pending Amount",                  "Settlement status"),
]

ORDER_HEADERS = [
    "S.No.", "Order ID", "Order Date", "Week No.", "Restaurant Name",
    "Order Status", "Mode of Payment", "Subtotal", "Packaging", "GST",
    "Net Order Value", "Service Fee", "TCS", "TDS 194O", "Net Payout",
    "Settlement Status", "Settlement Date", "Bank UTR",
]

def _find_col(df, *candidates):
    cols_lower = {c.lower().strip(): c for c in df.columns}
    for cand in candidates:
        key = cand.lower().strip()
        for col_key, col_name in cols_lower.items():
            if key in col_key:
                return col_name
    return None

def _process_invoices(invoice_paths, fw_start, fw_end, lw_start, lw_end):
    """Load all invoice files, concatenate, return full df."""
    frames = []
    for p in invoice_paths:
        try:
            df = load_invoice(p)
            frames.append(df)
        except Exception as e:
            print(f"Warning: could not load {p}: {e}")
    if not frames:
        raise ValueError("No valid invoice files could be read.")
    df = pd.concat(frames, ignore_index=True)
    return df

def _build_week_summary(df, weeks):
    """For each week range and each summary particular, compute totals."""
    rows = []
    for label, col_hint in SUMMARY_PARTICULARS:
        row = {"Particular": label}
        week_vals = []
        for (wstart, wend, wlabel) in weeks:
            wdf = df.copy()
            date_col = _find_col(df, "order date", "order_date")
            if date_col:
                wdf[date_col] = pd.to_datetime(wdf[date_col], errors="coerce")
                wdf = wdf[(wdf[date_col].dt.date >= wstart) & (wdf[date_col].dt.date <= wend)]
            val = 0
            if col_hint:
                col = _find_col(wdf, col_hint)
                if col:
                    if label in ("Settled Amount",):
                        settled = wdf[_find_col(wdf, "settlement status") or ""] if _find_col(wdf, "settlement status") else pd.Series(dtype=str)
                        payout_col = _find_col(wdf, "order level payout", "net payout")
                        if payout_col is not None and len(settled):
                            val = safe_sum(wdf.loc[wdf[col].str.lower().str.strip() == "settled", payout_col])
                    elif label in ("Pending Amount",):
                        settled = wdf[_find_col(wdf, "settlement status") or ""] if _find_col(wdf, "settlement status") else pd.Series(dtype=str)
                        payout_col = _find_col(wdf, "order level payout", "net payout")
                        if payout_col is not None and len(settled):
                            val = safe_sum(wdf.loc[wdf[col].str.lower().str.strip() == "pending", payout_col])
                    else:
                        val = safe_sum(wdf[col])
            elif label == "Gross Order Value":
                sub_col = _find_col(wdf, "subtotal items total")
                pkg_col = _find_col(wdf, "packaging charge")
                val  = (safe_sum(wdf[sub_col]) if sub_col else 0) + (safe_sum(wdf[pkg_col]) if pkg_col else 0)
            elif label == "Total Service + Platform Fee":
                base = _find_col(wdf, "base service fee")
                ldf  = _find_col(wdf, "long distance")
                pmf  = _find_col(wdf, "payment mechanism fee")
                val  = sum(safe_sum(wdf[c]) for c in [base, ldf, pmf] if c)
            elif label == "Total Deductions":
                svc  = _find_col(wdf, "service fee payment mechanism fee")
                gov  = _find_col(wdf, "government charges")
                oth  = _find_col(wdf, "other order-level deductions", "net deductions")
                val  = sum(safe_sum(wdf[c]) for c in [svc, gov, oth] if c)
            elif label == "Total Additions":
                can  = _find_col(wdf, "cancellation refund")
                tip  = _find_col(wdf, "tip for kitchen")
                tds  = _find_col(wdf, "tds 194")
                val  = sum(safe_sum(wdf[c]) for c in [can, tip, tds] if c)
            row[wlabel] = round(val, 2)
            week_vals.append(val)
        row["TOTAL"] = round(sum(week_vals), 2)
        rows.append(row)
    return rows

def _build_bank_weeks(df, weeks, bank_df):
    """Match each week's settled payout against bank statement."""
    result = []
    for (wstart, wend, wlabel) in weeks:
        date_col    = _find_col(df, "order date")
        status_col  = _find_col(df, "settlement status")
        payout_col  = _find_col(df, "order level payout", "net payout")
        settle_date = _find_col(df, "settlement date")

        wdf = df.copy()
        if date_col:
            wdf[date_col] = pd.to_datetime(wdf[date_col], errors="coerce")
            wdf = wdf[(wdf[date_col].dt.date >= wstart) & (wdf[date_col].dt.date <= wend)]

        settled = 0
        if status_col and payout_col:
            mask    = wdf[status_col].astype(str).str.lower().str.strip() == "settled"
            settled = round(safe_sum(wdf.loc[mask, payout_col]), 2)

        # Try to match UTRs / amounts in bank
        bank_match = None
        if bank_df is not None and settle_date:
            # Get UTRs for this week
            utr_col = _find_col(wdf, "bank utr", "utr")
            if utr_col:
                utrs = wdf[utr_col].dropna().unique().tolist()
                # Search bank statement for those UTRs
                bank_amt_col = None
                for bc in bank_df.columns:
                    if any(k in str(bc).lower() for k in ["credit", "deposit", "amount"]):
                        bank_amt_col = bc
                        break
                if bank_amt_col:
                    bank_desc_col = None
                    for bc in bank_df.columns:
                        if any(k in str(bc).lower() for k in ["narration", "description", "particular", "remark"]):
                            bank_desc_col = bc
                            break
                    if bank_desc_col:
                        matched = bank_df[bank_df[bank_desc_col].astype(str).apply(
                            lambda x: any(str(u) in x for u in utrs if len(str(u)) > 5)
                        )]
                        bank_match = round(safe_sum(matched[bank_amt_col]), 2)

        result.append((wlabel, settled, 0, settled, bank_match))
    return result

def _build_order_rows(df):
    rows = []
    date_col    = _find_col(df, "order date")
    id_col      = _find_col(df, "order id")
    week_col    = _find_col(df, "week no")
    name_col    = _find_col(df, "res. name", "res name", "restaurant name")
    status_col  = _find_col(df, "order status")
    pay_col     = _find_col(df, "mode of payment")
    sub_col     = _find_col(df, "subtotal items total")
    pkg_col     = _find_col(df, "packaging charge")
    gst_col     = _find_col(df, "total gst collected")
    nov_col     = _find_col(df, "net order value")
    svc_col     = _find_col(df, "service fee payment mechanism fee")
    tcs_col     = _find_col(df, "tax collected at source")
    tds_col     = _find_col(df, "tds 194o")
    payout_col  = _find_col(df, "order level payout", "net payout")
    sett_col    = _find_col(df, "settlement status")
    sdate_col   = _find_col(df, "settlement date")
    utr_col     = _find_col(df, "bank utr")

    for i, r in df.iterrows():
        rows.append({
            "S.No."            : i + 1,
            "Order ID"         : r.get(id_col,     "") if id_col else "",
            "Order Date"       : r.get(date_col,   "") if date_col else "",
            "Week No."         : r.get(week_col,   "") if week_col else "",
            "Restaurant Name"  : r.get(name_col,   "") if name_col else "",
            "Order Status"     : r.get(status_col, "") if status_col else "",
            "Mode of Payment"  : r.get(pay_col,    "") if pay_col else "",
            "Subtotal"         : r.get(sub_col,    0)  if sub_col else 0,
            "Packaging"        : r.get(pkg_col,    0)  if pkg_col else 0,
            "GST"              : r.get(gst_col,    0)  if gst_col else 0,
            "Net Order Value"  : r.get(nov_col,    0)  if nov_col else 0,
            "Service Fee"      : r.get(svc_col,    0)  if svc_col else 0,
            "TCS"              : r.get(tcs_col,    0)  if tcs_col else 0,
            "TDS 194O"         : r.get(tds_col,    0)  if tds_col else 0,
            "Net Payout"       : r.get(payout_col, 0)  if payout_col else 0,
            "Settlement Status": r.get(sett_col,   "") if sett_col else "",
            "Settlement Date"  : r.get(sdate_col,  "") if sdate_col else "",
            "Bank UTR"         : r.get(utr_col,    "") if utr_col else "",
        })
    return rows

def run_zomato(client_name, month, mode,
               first_week, last_week,
               invoice_paths, bank_path,
               progress_cb, output_dir):
    progress_cb(10)
    fw_s = parse_date(first_week[0])
    fw_e = parse_date(first_week[1])
    lw_s = parse_date(last_week[0])
    lw_e = parse_date(last_week[1])

    df = _process_invoices(invoice_paths, fw_s, fw_e, lw_s, lw_e)
    progress_cb(30)

    weeks = get_week_ranges(fw_s, fw_e, lw_s, lw_e)
    if mode == "consolidated":
        # single range covering entire month
        weeks = [(fw_s, lw_e, week_label(fw_s, lw_e))]

    bank_df = None
    if bank_path:
        try:
            bank_df = pd.read_excel(bank_path, header=0)
        except Exception:
            bank_df = None
    progress_cb(50)

    summary_rows = _build_week_summary(df, weeks)
    progress_cb(70)

    bank_weeks = _build_bank_weeks(df, weeks, bank_df)
    progress_cb(85)

    order_rows  = _build_order_rows(df)
    progress_cb(95)

    out_path = create_report_workbook(
        platform="Zomato",
        client_name=client_name,
        month=month,
        weeks=bank_weeks,
        summary_rows=summary_rows,
        order_rows=order_rows,
        order_headers=ORDER_HEADERS,
        out_dir=output_dir,
    )
    return out_path
