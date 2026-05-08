
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os
from datetime import datetime

WHITE="FFFFFF"; DARK_BG="1A1A2E"; ACCENT="E2B04C"; MID_GREY="2D2D3A"
ALT_ROW="F5F5F5"; BORDER_CLR="DDDDDD"
HDR_FONT=Font(name="Calibri",bold=True,color=WHITE,size=11)
HDR_FILL=PatternFill("solid",fgColor=DARK_BG)
TITLE_FONT=Font(name="Calibri",bold=True,color=ACCENT,size=14)
SECT_FONT=Font(name="Calibri",bold=True,color=WHITE,size=10)
SECT_FILL=PatternFill("solid",fgColor=MID_GREY)
DATA_FONT=Font(name="Calibri",size=10)
TOTAL_FONT=Font(name="Calibri",bold=True,size=10)
TOTAL_FILL=PatternFill("solid",fgColor="EAF0FB")
CENTER=Alignment(horizontal="center",vertical="center",wrap_text=True)
RIGHT=Alignment(horizontal="right",vertical="center")
LEFT=Alignment(horizontal="left",vertical="center",indent=1)
THIN=Side(style="thin",color=BORDER_CLR)
THIN_BDR=Border(left=THIN,right=THIN,top=THIN,bottom=THIN)
NUM_FMT="#,##0.00"

def create_report_workbook(platform, client_name, month, weeks,
                            summary_rows, order_rows, order_headers, out_dir):
    wb = Workbook()
    ws = wb.active
    ws.title = "Reconciliation Summary"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3
    ws.merge_cells("B2:I2")
    t=ws["B2"]; t.value=f"{platform.upper()} RECONCILIATION — {client_name} — {month}"
    t.font=TITLE_FONT; t.alignment=CENTER
    ws.row_dimensions[2].height=30
    ws.merge_cells("B3:I3")
    sub=ws["B3"]; sub.value=f"Generated: {datetime.now().strftime('%d %b %Y %H:%M')}   |   Platform: {platform}"
    sub.font=Font(name="Calibri",size=9,color="888888"); sub.alignment=CENTER
    hdr_row=5
    week_cols=["Particular"]+[w[0] for w in weeks]+["TOTAL"]
    for ci,hdr in enumerate(week_cols,start=2):
        cell=ws.cell(row=hdr_row,column=ci,value=hdr)
        cell.font=HDR_FONT; cell.fill=HDR_FILL; cell.alignment=CENTER; cell.border=THIN_BDR
        ws.column_dimensions[get_column_letter(ci)].width=max(16,len(hdr)+2)
    ws.row_dimensions[hdr_row].height=40
    row=hdr_row+1
    for sr in summary_rows:
        is_total=str(sr.get("Particular","")).upper().startswith("NET")
        fill=TOTAL_FILL if is_total else PatternFill("solid",fgColor=ALT_ROW if row%2==0 else WHITE)
        fnt=TOTAL_FONT if is_total else DATA_FONT
        for ci,col in enumerate(week_cols,start=2):
            val=sr.get(col,""); cell=ws.cell(row=row,column=ci,value=val)
            cell.font=fnt; cell.fill=fill
            cell.alignment=RIGHT if ci>2 else LEFT; cell.border=THIN_BDR
            if ci>2 and isinstance(val,(int,float)): cell.number_format=NUM_FMT
        ws.row_dimensions[row].height=18; row+=1
    row+=1
    ws.merge_cells(f"B{row}:{get_column_letter(len(week_cols)+1)}{row}")
    bh=ws[f"B{row}"]; bh.value="BANK RECONCILIATION"
    bh.font=SECT_FONT; bh.fill=SECT_FILL; bh.alignment=CENTER
    ws.row_dimensions[row].height=22; row+=1
    bank_hdrs=["Week","Zomato Settled (Rs.)","Bank Received (Rs.)","Difference (Rs.)","Status"]
    for ci,h in enumerate(bank_hdrs,start=2):
        cell=ws.cell(row=row,column=ci,value=h)
        cell.font=HDR_FONT; cell.fill=HDR_FILL; cell.alignment=CENTER; cell.border=THIN_BDR
    ws.row_dimensions[row].height=22; row+=1
    for w in weeks:
        lbl,settled,pending,total,bank_match=w
        diff=round(settled-(bank_match or 0),2)
        status="MATCHED" if abs(diff)<1 else "DIFF"
        s_fill=PatternFill("solid",fgColor="D5F5E3") if status=="MATCHED" else PatternFill("solid",fgColor="FDEBD0")
        for ci,v in enumerate([lbl,settled,bank_match or 0,diff,status],start=2):
            cell=ws.cell(row=row,column=ci,value=v)
            cell.font=DATA_FONT; cell.fill=s_fill; cell.alignment=CENTER; cell.border=THIN_BDR
            if ci in(3,4,5) and isinstance(v,float): cell.number_format=NUM_FMT
        ws.row_dimensions[row].height=18; row+=1
    ws.freeze_panes=f"B{hdr_row+1}"
    wo=wb.create_sheet("Order Detail")
    wo.sheet_view.showGridLines=False; wo.column_dimensions["A"].width=3
    for ci,h in enumerate(order_headers,start=2):
        cell=wo.cell(row=1,column=ci,value=h)
        cell.font=HDR_FONT; cell.fill=HDR_FILL; cell.alignment=CENTER; cell.border=THIN_BDR
        wo.column_dimensions[get_column_letter(ci)].width=max(14,len(h)+2)
    for ri,orow in enumerate(order_rows,start=2):
        fill=PatternFill("solid",fgColor=ALT_ROW if ri%2==0 else WHITE)
        for ci,h in enumerate(order_headers,start=2):
            val=orow.get(h,""); cell=wo.cell(row=ri,column=ci,value=val)
            cell.font=DATA_FONT; cell.fill=fill
            cell.alignment=RIGHT if isinstance(val,(int,float)) else LEFT; cell.border=THIN_BDR
            if isinstance(val,float): cell.number_format=NUM_FMT
    wo.freeze_panes="B2"
    fname=f"{platform}_{client_name}_{month}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx".replace(" ","_")
    fpath=os.path.join(out_dir,fname)
    wb.save(fpath)
    return fpath
