"""Credit peer-benchmark + internal-rating workbook generator.

Problem (from a live Freelancer lead, 20 Dec 2026): expert review of draft
financial-analysis guidance — peer comparison and lending-policy matching
(171 items) plus a risk register / internal credit rating (168 items).
This demo builds the working core such guidance describes: borrower ratios
as live formulas, peer-group medians, a weighted internal rating scorecard,
and lending-policy pass/fail checks, all formula-driven in one .xlsx.
Fictional data only. No macros.
"""
import csv, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.utils import get_column_letter

BASE=os.path.dirname(os.path.abspath(__file__))
HDR=PatternFill("solid",fgColor="1F3864"); HF=Font(bold=True,color="FFFFFF")
TITLE=Font(bold=True,size=14,color="1F3864"); BOLD=Font(bold=True)
THIN=Border(*[Side(style="thin",color="B0B0B0")]*4)
GROUPS=["Manufacturing","Trading","Services","NBFC-MFI"]

def style_header(ws,row,n):
    for c in range(1,n+1):
        cell=ws.cell(row=row,column=c); cell.fill=HDR; cell.font=HF
        cell.alignment=Alignment(horizontal="center",wrap_text=True); cell.border=THIN
def widths(ws,ws_widths):
    for i,w in enumerate(ws_widths,1): ws.column_dimensions[get_column_letter(i)].width=w

def load():
    with open(os.path.join(BASE,"data","borrowers.csv")) as f: return list(csv.DictReader(f))

def build(out=None):
    rows=load(); n=len(rows); last=n+1
    wb=Workbook()
    # Guide
    ws=wb.active; ws.title="Guide"; widths(ws,[110])
    lines=[("Credit Peer Benchmark & Internal Rating — demo",TITLE),
     ("Built around a live 20 Dec 2026 Freelancer lead: peer comparison + lending-policy matching and risk-register / internal credit rating guidance (Excel).",None),
     ("All borrowers are fictional. Yellow cells are inputs; every ratio, median, score and policy flag is a live Excel formula — change an input and the rating updates.",None),
     ("Sheets: Borrowers (inputs + ratios) | Peer_Benchmark (group medians) | Rating (weighted scorecard + grade) | Policy_Checks (lending-policy rules) | Dashboard | Checks.",None),
     ("Rating weights: leverage 25%, interest cover 25%, EBITDA margin 20%, liquidity 15%, qualitative (management/market/repayment) 15%. Grades: A >=80, BBB 65-79, BB 50-64, B 35-49, C <35.",None),
     ("Policy: D/E <=2.0, interest cover >=1.5x, current ratio >=1.1, Debt/EBITDA <=4.0x, EBITDA margin >=5%. 'Eligible' = all five pass.",None),
     ("Run: python3 make_data.py && python3 generate.py  |  Test: python3 -m pytest tests/ -q",None)]
    for i,(t,f) in enumerate(lines,1):
        c=ws.cell(row=i,column=1,value=t); c.alignment=Alignment(wrap_text=True)
        if f: c.font=f
        ws.row_dimensions[i].height=30 if i>1 else 22
    # Borrowers: A-O inputs, P-U ratios
    ws=wb.create_sheet("Borrowers")
    heads=["ID","Borrower","Peer group","Revenue (Cr)","EBITDA (Cr)","PAT (Cr)","Net worth (Cr)","Total debt (Cr)","Current assets (Cr)","Current liab. (Cr)","Interest (Cr)","Capital employed (Cr)","Mgmt /5","Market /5","Repay /5",
           "EBITDA margin %","D/E (x)","Interest cover (x)","Current ratio (x)","Debt/EBITDA (x)","ROCE %"]
    ws.append(heads); style_header(ws,1,len(heads)); ws.freeze_panes="D2"; ws.auto_filter.ref=f"A1:U{last}"
    inp=PatternFill("solid",fgColor="FFF2CC")
    keys=["borrower_id","borrower","peer_group","revenue_cr","ebitda_cr","pat_cr","net_worth_cr","total_debt_cr","current_assets_cr","current_liabilities_cr","interest_cr","capital_employed_cr","management_score","market_score","repayment_score"]
    for r,row in enumerate(rows,2):
        for c,k in enumerate(keys,1):
            v=row[k]
            try: v=float(v)
            except ValueError: pass
            cell=ws.cell(row=r,column=c,value=v); cell.fill=inp; cell.border=THIN
        formulas=[f"=IF(D{r}=0,0,E{r}/D{r})",f"=IF(G{r}=0,0,H{r}/G{r})",
                  f"=IF(K{r}=0,0,E{r}/K{r})",f"=IF(J{r}=0,0,I{r}/J{r})",
                  f"=IF(E{r}<=0,99,H{r}/E{r})",f"=IF(L{r}=0,0,E{r}/L{r})"]
        for c,f in enumerate(formulas,16):
            cell=ws.cell(row=r,column=c,value=f); cell.border=THIN
            cell.number_format='0.0%' if c in (16,21) else '0.00'
    widths(ws,[7,30,15]+[13]*12+[14]*6)
    # Peer benchmark: groups are contiguous blocks of 6 in Borrowers
    ws=wb.create_sheet("Peer_Benchmark")
    heads=["Peer group","Borrowers","Median margin %","Median D/E","Median int. cover","Median current ratio","Median Debt/EBITDA","Median ROCE %"]
    ws.append(heads); style_header(ws,1,len(heads))
    for i,g in enumerate(GROUPS):
        r=i+2; a=2+i*6; b=a+5
        ws.cell(row=r,column=1,value=g).font=BOLD
        ws.cell(row=r,column=2,value=f"=COUNTIF(Borrowers!$C$2:$C${last},A{r})")
        for c,col in enumerate("PQRSTU",3):
            cell=ws.cell(row=r,column=c,value=f"=MEDIAN(Borrowers!{col}{a}:{col}{b})")
            cell.number_format='0.0%' if c in (3,8) else '0.00'; cell.border=THIN
    widths(ws,[18,12,16,13,16,18,17,14])
    ws.cell(row=7,column=1,value="Medians are live MEDIAN formulas over each peer block in Borrowers.").font=BOLD
    # Rating
    ws=wb.create_sheet("Rating")
    heads=["ID","Borrower","Peer group","Leverage score","Cover score","Margin score","Liquidity score","Qualitative score","Total /100","Grade"]
    ws.append(heads); style_header(ws,1,len(heads)); ws.freeze_panes="D2"
    for r in range(2,last+1):
        ws.cell(row=r,column=1,value=f"=Borrowers!A{r}")
        ws.cell(row=r,column=2,value=f"=Borrowers!B{r}")
        ws.cell(row=r,column=3,value=f"=Borrowers!C{r}")
        ws.cell(row=r,column=4,value=f"=IF(Borrowers!Q{r}<=0.5,100,IF(Borrowers!Q{r}<=1,80,IF(Borrowers!Q{r}<=2,60,IF(Borrowers!Q{r}<=3,40,20))))")
        ws.cell(row=r,column=5,value=f"=IF(Borrowers!R{r}>=4,100,IF(Borrowers!R{r}>=2.5,80,IF(Borrowers!R{r}>=1.5,60,IF(Borrowers!R{r}>=1,40,20))))")
        ws.cell(row=r,column=6,value=f"=IF(Borrowers!P{r}>=0.25,100,IF(Borrowers!P{r}>=0.18,80,IF(Borrowers!P{r}>=0.12,60,IF(Borrowers!P{r}>=0.06,40,20))))")
        ws.cell(row=r,column=7,value=f"=IF(Borrowers!S{r}>=1.5,100,IF(Borrowers!S{r}>=1.25,80,IF(Borrowers!S{r}>=1.1,60,IF(Borrowers!S{r}>=1,40,20))))")
        ws.cell(row=r,column=8,value=f"=(Borrowers!M{r}+Borrowers!N{r}+Borrowers!O{r})/15*100")
        ws.cell(row=r,column=9,value=f"=ROUND(D{r}*0.25+E{r}*0.25+F{r}*0.2+G{r}*0.15+H{r}*0.15,1)")
        ws.cell(row=r,column=10,value=f"=IF(I{r}>=80,\"A\",IF(I{r}>=65,\"BBB\",IF(I{r}>=50,\"BB\",IF(I{r}>=35,\"B\",\"C\"))))")
        for c in range(1,11): ws.cell(row=r,column=c).border=THIN
    widths(ws,[7,30,15,15,13,13,15,16,11,9])
    # Policy checks
    ws=wb.create_sheet("Policy_Checks")
    heads=["ID","Borrower","D/E <=2","Cover >=1.5","Current >=1.1","Debt/EBITDA <=4","Margin >=5%","Breaches","Policy eligible?"]
    ws.append(heads); style_header(ws,1,len(heads)); ws.freeze_panes="C2"
    for r in range(2,last+1):
        ws.cell(row=r,column=1,value=f"=Borrowers!A{r}"); ws.cell(row=r,column=2,value=f"=Borrowers!B{r}")
        for c,f in enumerate([f"=--(Borrowers!Q{r}<=2)",f"=--(Borrowers!R{r}>=1.5)",
                              f"=--(Borrowers!S{r}>=1.1)",f"=--(Borrowers!T{r}<=4)",
                              f"=--(Borrowers!P{r}>=0.05)"],3):
            ws.cell(row=r,column=c,value=f)
        ws.cell(row=r,column=8,value=f"=5-SUM(C{r}:G{r})")
        ws.cell(row=r,column=9,value=f"=IF(H{r}=0,\"YES\",\"NO\")")
        for c in range(1,10): ws.cell(row=r,column=c).border=THIN
    ws.conditional_formatting.add(f"I2:I{last}",CellIsRule(operator="equal",formula=['"NO"'],fill=PatternFill("solid",fgColor="F8CBAD")))
    widths(ws,[7,30,11,12,13,16,12,10,15])
    # Dashboard
    ws=wb.create_sheet("Dashboard"); widths(ws,[34,16,4,18,14])
    ws["A1"]="Credit portfolio dashboard"; ws["A1"].font=TITLE
    kpis=[("Borrowers",f"=COUNTA(Borrowers!A2:A{last})",'0'),
          ("Policy eligible",f"=COUNTIF(Policy_Checks!I2:I{last},\"YES\")",'0'),
          ("Eligible %",f"=IF(B2=0,0,B3/B2)",'0.0%'),
          ("Average rating score",f"=AVERAGE(Rating!I2:I{last})",'0.0'),
          ("Median D/E (all)",f"=MEDIAN(Borrowers!Q2:Q{last})",'0.00'),
          ("Median interest cover",f"=MEDIAN(Borrowers!R2:R{last})",'0.00'),
          ("Borrowers with breaches",f"=COUNTIF(Policy_Checks!H2:H{last},\">0\")",'0'),
          ("Total debt (Rs Cr)",f"=SUM(Borrowers!H2:H{last})",'#,##0.0')]
    for i,(label,f,fmt) in enumerate(kpis,2):
        ws.cell(row=i,column=1,value=label).font=BOLD
        c=ws.cell(row=i,column=2,value=f); c.number_format=fmt; c.border=THIN
    ws["D1"]="Grade"; ws["E1"]="Borrowers"; style_header(ws,1,5)
    for i,g in enumerate(["A","BBB","BB","B","C"],2):
        ws.cell(row=i,column=4,value=g)
        ws.cell(row=i,column=5,value=f"=COUNTIF(Rating!J2:J{last},D{i})")
    ch=BarChart(); ch.title="Borrowers by internal grade"; ch.style=10
    ch.add_data(Reference(ws,min_col=5,min_row=1,max_row=6),titles_from_data=True)
    ch.set_categories(Reference(ws,min_col=4,min_row=2,max_row=6)); ch.height=7; ch.width=13
    ws.add_chart(ch,"A11")
    ws["D8"]="Policy"; ws["E8"]="Borrowers"
    ws["D9"]="Eligible"; ws["E9"]="=B3"; ws["D10"]="Breaches"; ws["E10"]=f"=B2-B3"
    pc=PieChart(); pc.title="Policy eligibility"
    pc.add_data(Reference(ws,min_col=5,min_row=8,max_row=10),titles_from_data=True)
    pc.set_categories(Reference(ws,min_col=4,min_row=9,max_row=10)); pc.height=7; pc.width=13
    ws.add_chart(pc,"A27")
    # Checks
    ws=wb.create_sheet("Checks"); widths(ws,[52,16,12])
    ws.append(["Check","Value","Status"]); style_header(ws,1,3)
    checks=[("Borrower count = 24",f"=COUNTA(Borrowers!A2:A{last})",f"=IF(B2=24,\"PASS\",\"FAIL\")"),
            ("Grade counts sum to borrowers","=SUM(Dashboard!E2:E6)",f"=IF(B3=Dashboard!B2,\"PASS\",\"FAIL\")"),
            ("Eligible + breaches = borrowers","=Dashboard!B3+Dashboard!E10",f"=IF(B4=Dashboard!B2,\"PASS\",\"FAIL\")"),
            ("Peer groups = 4",f"=COUNTA(Peer_Benchmark!A2:A5)",f"=IF(B5=4,\"PASS\",\"FAIL\")"),
            ("All rating scores 0-100",f"=SUMPRODUCT(--(Rating!I2:I{last}>=0),--(Rating!I2:I{last}<=100))",f"=IF(B6=Dashboard!B2,\"PASS\",\"FAIL\")"),
            ("Policy flags complete (YES+NO)",f"=COUNTIF(Policy_Checks!I2:I{last},\"YES\")+COUNTIF(Policy_Checks!I2:I{last},\"NO\")",f"=IF(B7=Dashboard!B2,\"PASS\",\"FAIL\")"),
            ("Breach counts 0-5",f"=SUMPRODUCT(--(Policy_Checks!H2:H{last}>=0),--(Policy_Checks!H2:H{last}<=5))",f"=IF(B8=Dashboard!B2,\"PASS\",\"FAIL\")")]
    for label,f,s in checks: ws.append([label,f,s])
    out=out or os.path.join(BASE,"credit-peer-rating.xlsx")
    wb.save(out); print("saved",out); return out

if __name__=="__main__": build()
