import csv
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.formatting.rule import CellIsRule
HDR=PatternFill("solid",fgColor="1F4E79"); HF=Font(color="FFFFFF",bold=True); TITLE=Font(size=16,bold=True)
def hdr(ws,row,vals):
    for i,v in enumerate(vals,1):
        c=ws.cell(row=row,column=i,value=v); c.fill=HDR; c.font=HF
def read(p):
    with open(p) as f: return list(csv.DictReader(f))
sales=read("data/sales.csv"); inv=read("data/inventory.csv"); rec=read("data/receivables.csv")
wb=Workbook()
ws=wb.active; ws.title="Guide"
ws["A1"]="Sales & Inventory MIS — Guide"; ws["A1"].font=TITLE
guide=["Fictional demo data (Apr-Sep 2026). Paste new rows into Raw_Sales / Inventory / Receivables; all summaries are live formulas.",
"Dashboard KPIs, Monthly, Customer, low-stock and receivables aging update automatically. As-of date for aging is on Dashboard (B2).",
"Checks sheet must show all PASS before sharing. No macros."]
for i,g in enumerate(guide,3): ws.cell(row=i,column=1,value=g)
ws.column_dimensions["A"].width=110

ws=wb.create_sheet("Raw_Sales"); hdr(ws,1,["Date","Customer","Product","Qty","Unit Price","Amount","Month"])
for r,row in enumerate(sales,2):
    ws.cell(row=r,column=1,value=datetime.fromisoformat(row["date"]).date())
    ws.cell(row=r,column=2,value=row["customer"]); ws.cell(row=r,column=3,value=row["product"])
    ws.cell(row=r,column=4,value=int(row["qty"])); ws.cell(row=r,column=5,value=float(row["unit_price"]))
    ws.cell(row=r,column=6,value=f"=D{r}*E{r}"); ws.cell(row=r,column=7,value=f'=TEXT(A{r},"yyyy-mm")')
    ws.cell(row=r,column=1).number_format="yyyy-mm-dd"
NS=len(sales)+1
ws.freeze_panes="A2"; ws.auto_filter.ref=f"A1:G{NS}"

ws=wb.create_sheet("Inventory"); hdr(ws,1,["Product","Stock Qty","Reorder Level","Unit Cost","Stock Value","Status"])
for r,row in enumerate(inv,2):
    ws.cell(row=r,column=1,value=row["product"]); ws.cell(row=r,column=2,value=int(row["stock_qty"]))
    ws.cell(row=r,column=3,value=int(row["reorder_level"])); ws.cell(row=r,column=4,value=float(row["unit_cost"]))
    ws.cell(row=r,column=5,value=f"=B{r}*D{r}"); ws.cell(row=r,column=6,value=f'=IF(B{r}<=C{r},"LOW STOCK","OK")')
NI=len(inv)+1
ws.conditional_formatting.add(f"F2:F{NI}",CellIsRule(operator="equal",formula=['"LOW STOCK"'],fill=PatternFill("solid",fgColor="FCE4E4")))

ws=wb.create_sheet("Receivables"); hdr(ws,1,["Invoice","Customer","Due Date","Amount","Paid","Outstanding","Days Overdue","Bucket"])
for r,row in enumerate(rec,2):
    ws.cell(row=r,column=1,value=row["invoice"]); ws.cell(row=r,column=2,value=row["customer"])
    ws.cell(row=r,column=3,value=datetime.fromisoformat(row["due_date"]).date()); ws.cell(row=r,column=3).number_format="yyyy-mm-dd"
    ws.cell(row=r,column=4,value=float(row["amount"])); ws.cell(row=r,column=5,value=float(row["paid"]))
    ws.cell(row=r,column=6,value=f"=D{r}-E{r}")
    ws.cell(row=r,column=7,value=f'=IF(F{r}<=0,0,MAX(0,Dashboard!$B$2-C{r}))')
    ws.cell(row=r,column=8,value=f'=IF(F{r}<=0,"Paid",IF(G{r}=0,"Current",IF(G{r}<=30,"1-30",IF(G{r}<=60,"31-60","60+"))))')
NR=len(rec)+1; ws.freeze_panes="A2"; ws.auto_filter.ref=f"A1:H{NR}"

months=["2026-04","2026-05","2026-06","2026-07","2026-08","2026-09"]
ws=wb.create_sheet("Monthly"); hdr(ws,1,["Month","Sales","Qty","Invoices(lines)","Avg Line Value"])
for r,m in enumerate(months,2):
    ws.cell(row=r,column=1,value=m)
    ws.cell(row=r,column=2,value=f'=SUMIF(Raw_Sales!$G$2:$G${NS},$A{r},Raw_Sales!$F$2:$F${NS})')
    ws.cell(row=r,column=3,value=f'=SUMIF(Raw_Sales!$G$2:$G${NS},$A{r},Raw_Sales!$D$2:$D${NS})')
    ws.cell(row=r,column=4,value=f'=COUNTIF(Raw_Sales!$G$2:$G${NS},$A{r})')
    ws.cell(row=r,column=5,value=f'=IF(D{r}=0,0,B{r}/D{r})')

customers=sorted({r["customer"] for r in sales})
ws=wb.create_sheet("Customer"); hdr(ws,1,["Customer","Sales","Share %","Outstanding"])
for r,c in enumerate(customers,2):
    ws.cell(row=r,column=1,value=c)
    ws.cell(row=r,column=2,value=f'=SUMIF(Raw_Sales!$B$2:$B${NS},$A{r},Raw_Sales!$F$2:$F${NS})')
    ws.cell(row=r,column=3,value=f'=IF(SUM($B$2:$B${len(customers)+1})=0,0,B{r}/SUM($B$2:$B${len(customers)+1}))')
    ws.cell(row=r,column=3).number_format="0.0%"
    ws.cell(row=r,column=4,value=f'=SUMIF(Receivables!$B$2:$B${NR},$A{r},Receivables!$F$2:$F${NR})')

ws=wb.create_sheet("Dashboard"); ws["A1"]="Sales & Inventory MIS Dashboard"; ws["A1"].font=TITLE
ws["A2"]="As-of date"; ws["B2"]=datetime(2026,10,15).date(); ws["B2"].number_format="yyyy-mm-dd"
kpis=[("Total Sales",f"=SUM(Raw_Sales!F2:F{NS})"),("Total Qty Sold",f"=SUM(Raw_Sales!D2:D{NS})"),
("Stock Value",f"=SUM(Inventory!E2:E{NI})"),("Low-Stock Products",f'=COUNTIF(Inventory!F2:F{NI},"LOW STOCK")'),
("Total Outstanding",f"=SUM(Receivables!F2:F{NR})"),("Overdue Outstanding",f'=SUMIFS(Receivables!F2:F{NR},Receivables!G2:G{NR},">0")'),
("Overdue Invoices",f'=COUNTIFS(Receivables!F2:F{NR},">0",Receivables!G2:G{NR},">0")'),
("Best Month Sales",f"=MAX(Monthly!B2:B7)")]
hdr(ws,4,["KPI","Value"])
for r,(k,f) in enumerate(kpis,5): ws.cell(row=r,column=1,value=k); ws.cell(row=r,column=2,value=f)
ws.column_dimensions["A"].width=28; ws.column_dimensions["B"].width=20
# aging table
hdr(ws,14,["Aging Bucket","Outstanding"])
for r,b in enumerate(["Current","1-30","31-60","60+"],15):
    ws.cell(row=r,column=1,value=b)
    ws.cell(row=r,column=2,value=f'=SUMIF(Receivables!$H$2:$H${NR},$A{r},Receivables!$F$2:$F${NR})')
ch=BarChart(); ch.title="Monthly Sales"; ch.add_data(Reference(wb["Monthly"],min_col=2,min_row=1,max_row=7)); ch.set_categories(Reference(wb["Monthly"],min_col=1,min_row=2,max_row=7)); ws.add_chart(ch,"D4")
ch=LineChart(); ch.title="Monthly Qty"; ch.add_data(Reference(wb["Monthly"],min_col=3,min_row=1,max_row=7)); ch.set_categories(Reference(wb["Monthly"],min_col=1,min_row=2,max_row=7)); ws.add_chart(ch,"D20")
ch=PieChart(); ch.title="Aging"; ch.add_data(Reference(ws,min_col=2,min_row=14,max_row=18)); ch.set_categories(Reference(ws,min_col=1,min_row=15,max_row=18)); ws.add_chart(ch,"L4")

ws=wb.create_sheet("Checks"); hdr(ws,1,["#","Check","Result"])
checks=[("Monthly sales = raw sales",f'=IF(ROUND(SUM(Monthly!B2:B7)-SUM(Raw_Sales!F2:F{NS}),2)=0,"PASS","FAIL")'),
("Customer sales = raw sales",f'=IF(ROUND(SUM(Customer!B2:B{len(customers)+1})-SUM(Raw_Sales!F2:F{NS}),2)=0,"PASS","FAIL")'),
("Aging + paid = receivables amount",f'=IF(ROUND(SUM(Dashboard!B15:B18)+SUM(Receivables!E2:E{NR})-SUM(Receivables!D2:D{NR}),2)=0,"PASS","FAIL")'),
("No negative outstanding",f'=IF(COUNTIF(Receivables!F2:F{NR},"<0")=0,"PASS","FAIL")'),
("Inventory value positive",f'=IF(SUM(Inventory!E2:E{NI})>0,"PASS","FAIL")')]
for r,(name,f) in enumerate(checks,2): ws.cell(row=r,column=1,value=r-1); ws.cell(row=r,column=2,value=name); ws.cell(row=r,column=3,value=f)
wb.active=wb["Dashboard"]
wb.save("sales-inventory-mis.xlsx"); print("saved",NS,NI,NR)
