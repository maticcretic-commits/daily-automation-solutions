import csv, subprocess, os, glob
from openpyxl import load_workbook
def truth():
    sales=list(csv.DictReader(open("data/sales.csv")))
    total=sum(int(r["qty"])*float(r["unit_price"]) for r in sales)
    rec=list(csv.DictReader(open("data/receivables.csv")))
    out=sum(float(r["amount"])-float(r["paid"]) for r in rec)
    inv=list(csv.DictReader(open("data/inventory.csv")))
    low=sum(1 for r in inv if int(r["stock_qty"])<=int(r["reorder_level"]))
    return total,out,low
def test_formulas_present():
    wb=load_workbook("sales-inventory-mis.xlsx")
    assert wb["Dashboard"]["B5"].value.startswith("=SUM")
    assert wb["Checks"]["C2"].value.startswith("=IF")
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value,str) and c.value.startswith("="):
                    assert "TEXTJOIN" not in c.value and "STDEV.P" not in c.value
def test_recalc_matches_truth():
    os.makedirs("/tmp/recalc14",exist_ok=True)
    subprocess.run(["soffice","--headless","--convert-to","xlsx","--outdir","/tmp/recalc14","sales-inventory-mis.xlsx"],check=True,capture_output=True,timeout=120)
    wb=load_workbook("/tmp/recalc14/sales-inventory-mis.xlsx",data_only=True)
    total,out,low=truth()
    assert abs(wb["Dashboard"]["B5"].value-total)<0.01
    assert abs(wb["Dashboard"]["B9"].value-out)<0.01
    assert wb["Dashboard"]["B8"].value==low
    for r in range(2,7): assert wb["Checks"].cell(row=r,column=3).value=="PASS"
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                assert not (isinstance(c.value,str) and c.value.startswith("#") and len(c.value)>1), (ws.title,c.coordinate,c.value)
