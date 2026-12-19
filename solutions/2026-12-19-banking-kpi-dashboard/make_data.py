"""Deterministic fictional banking dataset for the Banking KPI demo."""
import csv, json, random
from pathlib import Path
random.seed(20261219)
OUT=Path(__file__).parent/"data"; OUT.mkdir(exist_ok=True)
branches=[("BR01","Patna Central","Bihar"),("BR02","Gaya","Bihar"),("BR03","Muzaffarpur","Bihar"),("BR04","Bengaluru North","Karnataka"),("BR05","Mysuru","Karnataka"),("BR06","Pune West","Maharashtra"),("BR07","Nagpur","Maharashtra"),("BR08","Lucknow","Uttar Pradesh"),("BR09","Kanpur","Uttar Pradesh"),("BR10","Indore","Madhya Pradesh"),("BR11","Jaipur","Rajasthan"),("BR12","Surat","Gujarat")]
products=["Home Loan","MSME Loan","Agri Loan","Personal Loan","Vehicle Loan","Gold Loan"]
# loans: id, branch, product, sanctioned, outstanding, dpd, rate
loans=[]
for i in range(1,361):
    b=random.choice(branches)[0]; p=random.choice(products)
    sanc=random.choice([200000,500000,1000000,1500000,2500000,4000000,6000000])
    out=round(sanc*random.uniform(0.35,0.98),0)
    r=random.random(); dpd=0 if r<0.78 else random.choice([5,15,35,45,65,95,120,180])
    rate={"Home Loan":8.6,"MSME Loan":11.2,"Agri Loan":9.5,"Personal Loan":13.5,"Vehicle Loan":10.4,"Gold Loan":9.8}[p]+random.choice([-0.3,0,0.3])
    loans.append([f"L{i:04d}",b,p,sanc,int(out),dpd,round(rate,2)])
# deposits: id, branch, type(CASA/TD), balance, rate
deps=[]
for i in range(1,601):
    b=random.choice(branches)[0]; t=random.choices(["Savings","Current","Term Deposit"],weights=[45,10,45])[0]
    bal=int(random.choice([15000,40000,85000,150000,300000,600000,1200000])*random.uniform(0.6,1.6)*3.5)
    rate={"Savings":2.7,"Current":0.0,"Term Deposit":6.8}[t]
    deps.append([f"D{i:04d}",b,t,bal,rate])
with open(OUT/"loans.csv","w",newline="") as f:
    w=csv.writer(f); w.writerow(["loan_id","branch","product","sanctioned","outstanding","dpd","rate_pct"]); w.writerows(loans)
with open(OUT/"deposits.csv","w",newline="") as f:
    w=csv.writer(f); w.writerow(["deposit_id","branch","type","balance","rate_pct"]); w.writerows(deps)
adv=sum(r[4] for r in loans); dep=sum(r[3] for r in deps)
casa=sum(r[3] for r in deps if r[2] in("Savings","Current"))
npa=sum(r[4] for r in loans if r[5]>90); par30=sum(r[4] for r in loans if r[5]>30)
gt={"branches":branches,"loan_count":len(loans),"deposit_count":len(deps),"advances":adv,"deposits":dep,
"casa":casa,"casa_ratio":round(casa/dep*100,2),"cd_ratio":round(adv/dep*100,2),
"gnpa_amount":npa,"gnpa_ratio":round(npa/adv*100,2),"par30_amount":par30,"par30_ratio":round(par30/adv*100,2),
"npa_accounts":sum(1 for r in loans if r[5]>90),
"wtd_loan_rate":round(sum(r[4]*r[6] for r in loans)/adv,2),
"wtd_dep_rate":round(sum(r[3]*r[4] for r in deps)/dep,2)}
gt["nim_proxy"]=round(gt["wtd_loan_rate"]-gt["wtd_dep_rate"],2)
(OUT/"ground_truth.json").write_text(json.dumps(gt,indent=2))
print(json.dumps(gt,indent=2))
