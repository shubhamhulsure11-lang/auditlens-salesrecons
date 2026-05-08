
from flask import Flask, request, jsonify, send_from_directory, render_template
import os, uuid, pandas as pd
from utils import parse_date, load_invoice, safe_sum, week_label, get_week_ranges
from excel_writer import create_report_workbook
from datetime import datetime

app = Flask(__name__, static_folder="static", template_folder="templates")
UPLOAD_FOLDER = "uploads"
OUTPUT_FOLDER = "outputs"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)
PROGRESS = {}

def set_progress(task_id, pct): PROGRESS[task_id] = pct

@app.route("/")
def index(): return render_template("index.html")

@app.route("/ping")
def ping(): return "OK", 200

@app.route("/progress/<task_id>")
def progress(task_id): return jsonify({"progress": PROGRESS.get(task_id, 0)})

@app.route("/download/<filename>")
def download(filename): return send_from_directory(OUTPUT_FOLDER, filename, as_attachment=True)

def _save_files(files, prefix):
    paths = []
    for f in files:
        path = os.path.join(UPLOAD_FOLDER, f"{prefix}_{uuid.uuid4().hex}_{f.filename}")
        f.save(path); paths.append(path)
    return paths

def _find_col(df, *hints):
    for h in hints:
        for c in df.columns:
            if h.lower() in str(c).lower(): return c
    return None

def _process(invoice_paths):
    frames = []
    for p in invoice_paths:
        try: frames.append(load_invoice(p))
        except Exception as e: print(f"Skipping {p}: {e}")
    if not frames: raise ValueError("No valid invoice files could be read.")
    return pd.concat(frames, ignore_index=True)

def _build_summary(df, weeks, particulars):
    rows = []
    for label, hint in particulars:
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
                if col: val = safe_sum(wdf[col])
            row[wl] = round(val, 2); week_vals.append(val)
        row["TOTAL"] = round(sum(week_vals), 2)
        rows.append(row)
    return rows

def _build_bank_weeks(df, weeks, bank_df):
    result = []
    for (ws_, we_, wl) in weeks:
        dc = _find_col(df, "order date"); sc = _find_col(df, "settlement status")
        pc = _find_col(df, "order level payout", "payout")
        wdf = df.copy()
        if dc:
            wdf[dc] = pd.to_datetime(wdf[dc], errors="coerce")
            wdf = wdf[(wdf[dc].dt.date >= ws_) & (wdf[dc].dt.date <= we_)]
        settled = 0
        if sc and pc:
            settled = round(safe_sum(wdf.loc[wdf[sc].astype(str).str.lower().str.strip()=="settled", pc]), 2)
        result.append((wl, settled, 0, settled, None))
    return result

ZOMATO_PARTS = [
    ("Subtotal / Items Total","Subtotal items total"),
    ("Packaging Charge","Packaging charge"),
    ("Gross Order Value","Net order value"),
    ("Total GST Collected","Total GST collected"),
    ("Base Service Fee","Base service fee"),
    ("Payment Mechanism Fee","Payment mechanism fee"),
    ("TCS","Tax collected at source"),
    ("TDS 194O","TDS 194O"),
    ("GST on Service Fee","Taxes on service fee"),
    ("Cancellation Refund","cancellation refund"),
    ("Tip","Tip for kitchen"),
    ("NET PAYOUT","Order level Payout"),
]

SWIGGY_PARTS = [
    ("Gross Order Value","gross order value"),
    ("Restaurant Discount","restaurant discount"),
    ("Net Order Value","net order value"),
    ("Commission","commission"),
    ("GST on Commission","gst on commission"),
    ("TDS 194H","tds 194h"),
    ("TCS","tcs"),
    ("NET PAYOUT","payout"),
]

ZOMATO_HDRS = ["S.No.","Order ID","Order Date","Week","Restaurant","Status",
               "Payment Mode","Subtotal","GST","Net Order Value",
               "Service Fee","TCS","TDS","Net Payout","Settlement","Settle Date","UTR"]

SWIGGY_HDRS = ["S.No.","Order ID","Order Date","Restaurant","Status",
               "Payment Mode","Gross Value","Commission","TDS","TCS",
               "Net Payout","Settlement","Settle Date","UTR"]

def _order_rows_zomato(df):
    rows = []
    for i, r in df.iterrows():
        g = lambda *h: r.get(_find_col(df,*h) or "__", "")
        rows.append({"S.No.":i+1,"Order ID":g("order id"),"Order Date":g("order date"),
            "Week":g("week no"),"Restaurant":g("res. name","restaurant name"),
            "Status":g("order status"),"Payment Mode":g("mode of payment"),
            "Subtotal":g("subtotal items total"),"GST":g("total gst"),
            "Net Order Value":g("net order value"),"Service Fee":g("service fee","base service"),
            "TCS":g("tax collected at source"),"TDS":g("tds 194o"),
            "Net Payout":g("order level payout","payout"),"Settlement":g("settlement status"),
            "Settle Date":g("settlement date"),"UTR":g("bank utr","utr")})
    return rows

def _order_rows_swiggy(df):
    rows = []
    for i, r in df.iterrows():
        g = lambda *h: r.get(_find_col(df,*h) or "__", "")
        rows.append({"S.No.":i+1,"Order ID":g("order id"),"Order Date":g("order date"),
            "Restaurant":g("restaurant name","res name"),"Status":g("order status"),
            "Payment Mode":g("payment mode","mode of payment"),"Gross Value":g("gross order value"),
            "Commission":g("commission"),"TDS":g("tds"),"TCS":g("tcs"),
            "Net Payout":g("payout"),"Settlement":g("settlement status"),
            "Settle Date":g("settlement date"),"UTR":g("utr")})
    return rows

@app.route("/upload", methods=["POST"])
def upload_zomato():
    tid=request.form.get("taskid",uuid.uuid4().hex)
    client=request.form.get("clientname","Client"); month=request.form.get("month","")
    mode=request.form.get("reconmode","weekly")
    fw_s=request.form.get("firstweekstart",""); fw_e=request.form.get("firstweekend","")
    lw_s=request.form.get("lastweekstart","");  lw_e=request.form.get("lastweekend","")
    inv_paths=_save_files(request.files.getlist("invoices"),"zinv")
    bank_files=request.files.getlist("bankFile")
    bank_path=_save_files(bank_files,"zbank")[0] if bank_files else None
    try:
        set_progress(tid,10); df=_process(inv_paths); set_progress(tid,30)
        fw_s=parse_date(fw_s); lw_e=parse_date(lw_e)
        fw_e=parse_date(fw_e); lw_s=parse_date(lw_s)
        weeks=get_week_ranges(fw_s,fw_e,lw_s,lw_e)
        if mode=="consolidated": weeks=[(fw_s,lw_e,week_label(fw_s,lw_e))]
        bank_df=None
        if bank_path:
            try: bank_df=pd.read_excel(bank_path,header=0)
            except: pass
        set_progress(tid,50)
        summary=_build_summary(df,weeks,ZOMATO_PARTS); set_progress(tid,70)
        bw=_build_bank_weeks(df,weeks,bank_df)
        order_rows=_order_rows_zomato(df); set_progress(tid,90)
        out=create_report_workbook("Zomato",client,month,bw,summary,order_rows,ZOMATO_HDRS,OUTPUT_FOLDER)
        set_progress(tid,100)
        fn=os.path.basename(out)
        return jsonify({"success":True,"message":"Reconciliation complete!","filename":fn,"downloadurl":f"/download/{fn}"})
    except Exception as e:
        set_progress(tid,0); return jsonify({"success":False,"message":str(e)}),500

@app.route("/uploadswiggy", methods=["POST"])
def upload_swiggy():
    tid=request.form.get("taskid",uuid.uuid4().hex)
    client=request.form.get("clientName","Client"); month=request.form.get("month","")
    fw_s=request.form.get("firstWeekStart",""); fw_e=request.form.get("firstWeekEnd","")
    lw_s=request.form.get("lastWeekStart","");  lw_e=request.form.get("lastWeekEnd","")
    inv_paths=_save_files(request.files.getlist("invoices"),"sinv")
    bank_path=(_save_files(request.files.getlist("bankFile"),"sbank") or [None])[0]
    try:
        set_progress(tid,10); df=_process(inv_paths); set_progress(tid,30)
        fw_s=parse_date(fw_s); lw_e=parse_date(lw_e)
        fw_e=parse_date(fw_e); lw_s=parse_date(lw_s)
        weeks=get_week_ranges(fw_s,fw_e,lw_s,lw_e); set_progress(tid,50)
        summary=_build_summary(df,weeks,SWIGGY_PARTS); set_progress(tid,70)
        bw=_build_bank_weeks(df,weeks,None)
        order_rows=_order_rows_swiggy(df); set_progress(tid,90)
        out=create_report_workbook("Swiggy",client,month,bw,summary,order_rows,SWIGGY_HDRS,OUTPUT_FOLDER)
        set_progress(tid,100)
        fn=os.path.basename(out)
        return jsonify({"success":True,"message":"Swiggy reconciliation complete!","filename":fn,"downloadurl":f"/download/{fn}"})
    except Exception as e:
        set_progress(tid,0); return jsonify({"success":False,"message":str(e)}),500

@app.route("/uploadswiggy-dineout", methods=["POST"])
def upload_dineout():
    tid=request.form.get("taskid",uuid.uuid4().hex)
    client=request.form.get("clientName","Client"); month=request.form.get("month","")
    inv_paths=_save_files(request.files.getlist("invoices"),"dinv")
    try:
        set_progress(tid,10); df=_process(inv_paths); set_progress(tid,50)
        hdrs=list(df.columns[:15])
        summary=[{"Particular":"Total Orders","TOTAL":len(df)}]
        for h in hdrs[1:]:
            if pd.to_numeric(df[h],errors="coerce").notna().any():
                summary.append({"Particular":h,"TOTAL":round(safe_sum(df[h]),2)})
        order_rows=[{h:r.get(h,"") for h in hdrs} for _,r in df.iterrows()]
        set_progress(tid,90)
        out=create_report_workbook("Dineout",client,month,[],summary,order_rows,hdrs,OUTPUT_FOLDER)
        set_progress(tid,100); fn=os.path.basename(out)
        return jsonify({"success":True,"message":"Dineout reconciliation complete!","filename":fn,"downloadurl":f"/download/{fn}"})
    except Exception as e:
        set_progress(tid,0); return jsonify({"success":False,"message":str(e)}),500

@app.route("/uploadzomato-pay", methods=["POST"])
def upload_zpay():
    tid=request.form.get("taskid",uuid.uuid4().hex)
    client=request.form.get("clientName","Client"); month=request.form.get("month","")
    fw_s=request.form.get("firstWeekStart",""); fw_e=request.form.get("firstWeekEnd","")
    lw_s=request.form.get("lastWeekStart","");  lw_e=request.form.get("lastWeekEnd","")
    inv_paths=_save_files(request.files.getlist("invoices"),"zpay")
    try:
        set_progress(tid,10); df=_process(inv_paths)
        fw_s=parse_date(fw_s); lw_e=parse_date(lw_e)
        fw_e=parse_date(fw_e); lw_s=parse_date(lw_s)
        weeks=get_week_ranges(fw_s,fw_e,lw_s,lw_e); set_progress(tid,50)
        hdrs=list(df.columns[:12])
        summary=[{"Particular":h,"TOTAL":round(safe_sum(df[h]),2)} for h in hdrs[1:] if pd.to_numeric(df[h],errors="coerce").notna().any()]
        order_rows=[{h:r.get(h,"") for h in hdrs} for _,r in df.iterrows()]
        set_progress(tid,90)
        out=create_report_workbook("ZomatoPay",client,month,[],summary,order_rows,hdrs,OUTPUT_FOLDER)
        set_progress(tid,100); fn=os.path.basename(out)
        return jsonify({"success":True,"message":"Zomato Pay reconciliation complete!","filename":fn,"downloadurl":f"/download/{fn}"})
    except Exception as e:
        set_progress(tid,0); return jsonify({"success":False,"message":str(e)}),500

@app.route("/uploadpaytm", methods=["POST"])
def upload_paytm():
    tid=request.form.get("taskid",uuid.uuid4().hex)
    client=request.form.get("clientName","Client"); month=request.form.get("month","")
    inv_paths=_save_files(request.files.getlist("invoices"),"paytm")
    try:
        set_progress(tid,10); df=_process(inv_paths); set_progress(tid,50)
        hdrs=list(df.columns[:14])
        summary=[{"Particular":h,"TOTAL":round(safe_sum(df[h]),2)} for h in hdrs[1:] if pd.to_numeric(df[h],errors="coerce").notna().any()]
        order_rows=[{h:r.get(h,"") for h in hdrs} for _,r in df.iterrows()]
        set_progress(tid,90)
        out=create_report_workbook("Paytm",client,month,[],summary,order_rows,hdrs,OUTPUT_FOLDER)
        set_progress(tid,100); fn=os.path.basename(out)
        return jsonify({"success":True,"message":"Paytm reconciliation complete!","filename":fn,"downloadurl":f"/download/{fn}"})
    except Exception as e:
        set_progress(tid,0); return jsonify({"success":False,"message":str(e)}),500

if __name__ == "__main__":
    app.run(debug=True, port=5000)
