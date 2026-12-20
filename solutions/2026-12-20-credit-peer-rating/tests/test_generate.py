import csv, os, statistics, subprocess, sys, tempfile
BASE=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0,BASE)

def ground():
    with open(os.path.join(BASE,"data","borrowers.csv")) as f: rows=list(csv.DictReader(f))
    for r in rows:
        for k in list(r):
            try: r[k]=float(r[k])
            except ValueError: pass
        r["margin"]=r["ebitda_cr"]/r["revenue_cr"]; r["de"]=r["total_debt_cr"]/r["net_worth_cr"]
        r["icr"]=r["ebitda_cr"]/r["interest_cr"]; r["cr"]=r["current_assets_cr"]/r["current_liabilities_cr"]
        r["dte"]=r["total_debt_cr"]/r["ebitda_cr"]
        r["eligible"]=r["de"]<=2 and r["icr"]>=1.5 and r["cr"]>=1.1 and r["dte"]<=4 and r["margin"]>=0.05
    return rows

def recalc():
    import generate
    out=os.path.join(BASE,"credit-peer-rating.xlsx"); generate.build(out)
    with tempfile.TemporaryDirectory() as td:
        subprocess.run(["soffice","--headless","--convert-to","xlsx","--outdir",td,out],
                       check=True,capture_output=True,timeout=120)
        from openpyxl import load_workbook
        return load_workbook(os.path.join(td,"credit-peer-rating.xlsx"),data_only=True)

WB=None
def wb():
    global WB
    if WB is None: WB=recalc()
    return WB

def test_checks_pass():
    ws=wb()["Checks"]
    assert [ws.cell(row=r,column=3).value for r in range(2,9)]==["PASS"]*7

def test_dashboard_vs_ground_truth():
    rows=ground(); ws=wb()["Dashboard"]
    assert ws["B2"].value==24
    assert ws["B3"].value==sum(r["eligible"] for r in rows)
    assert abs(ws["B6"].value-statistics.median(r["de"] for r in rows))<0.01
    assert abs(ws["B9"].value-sum(r["total_debt_cr"] for r in rows))<0.2

def test_peer_median():
    rows=[r for r in ground() if r["peer_group"]=="Manufacturing"]
    ws=wb()["Peer_Benchmark"]
    assert ws["B2"].value==6
    assert abs(ws["D2"].value-statistics.median(r["de"] for r in rows))<0.01

def test_grades_sum():
    ws=wb()["Dashboard"]
    assert sum(ws.cell(row=r,column=5).value for r in range(2,7))==24
