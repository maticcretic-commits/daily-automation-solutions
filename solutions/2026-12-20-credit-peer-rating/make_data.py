"""Deterministic fictional borrower data for peer benchmarking + internal rating."""
import csv, random, os
random.seed(20261220)
groups = {
 "Manufacturing": (18, 32, 0.8, 2.6),
 "Trading": (6, 16, 1.2, 3.4),
 "Services": (22, 42, 0.3, 1.6),
 "NBFC-MFI": (14, 28, 2.0, 4.8),
}
rows=[]
bid=1
for g,(mlo,mhi,dlo,dhi) in groups.items():
    for i in range(6):
        rev=round(random.uniform(8,120),2)  # Rs crore
        margin=random.uniform(mlo,mhi)/100
        ebitda=round(rev*margin,2)
        nw=round(rev*random.uniform(0.25,0.7),2)
        debt=round(nw*random.uniform(dlo,dhi),2)
        interest=round(debt*random.uniform(0.08,0.13),2)
        pat=round(ebitda-interest-rev*random.uniform(0.02,0.06),2)
        ca=round(rev*random.uniform(0.22,0.45),2)
        cl=round(ca/random.uniform(0.85,1.9),2)
        rows.append({
         "borrower_id":f"B{bid:02d}","borrower":f"{g.split('-')[0]} Borrower {i+1} (fictional)",
         "peer_group":g,"revenue_cr":rev,"ebitda_cr":ebitda,"pat_cr":pat,
         "net_worth_cr":nw,"total_debt_cr":debt,"current_assets_cr":ca,
         "current_liabilities_cr":cl,"interest_cr":interest,
         "capital_employed_cr":round(nw+debt,2),
         "management_score":random.randint(2,5),"market_score":random.randint(2,5),
         "repayment_score":random.randint(2,5)})
        bid+=1
os.makedirs(os.path.join(os.path.dirname(__file__),"data"),exist_ok=True)
p=os.path.join(os.path.dirname(__file__),"data","borrowers.csv")
with open(p,"w",newline="") as f:
    w=csv.DictWriter(f,fieldnames=list(rows[0])); w.writeheader(); w.writerows(rows)
print(f"wrote {len(rows)} borrowers to {p}")
