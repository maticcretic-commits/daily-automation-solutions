import csv, random, os
from datetime import date, timedelta
random.seed(20261214)
os.makedirs("data", exist_ok=True)
customers=["Sharma Traders","Patna Retail Co","Ganga Stores","Kumar Enterprises","City Mart","FreshKart","Anand Distributors","Metro Wholesale"]
products=[("Rice 25kg",1450,1200),("Wheat Flour 10kg",420,340),("Mustard Oil 1L",185,150),("Sugar 1kg",45,38),("Dal Arhar 1kg",165,135),("Tea 500g",240,195),("Detergent 1kg",120,92),("Soap Pack",95,70),("Biscuits Carton",680,540),("Milk Powder 400g",310,255)]
sales=[]; inv_no=1001
d=date(2026,4,1)
while d<=date(2026,9,30):
    for _ in range(random.randint(2,5)):
        c=random.choice(customers); p,price,cost=random.choice(products); qty=random.randint(5,80)
        sales.append([d.isoformat(),c,p,qty,price]); 
    d+=timedelta(days=1)
with open("data/sales.csv","w",newline="") as f:
    w=csv.writer(f); w.writerow(["date","customer","product","qty","unit_price"]); w.writerows(sales)
with open("data/inventory.csv","w",newline="") as f:
    w=csv.writer(f); w.writerow(["product","stock_qty","reorder_level","unit_cost"])
    for p,price,cost in products:
        w.writerow([p,random.choice([12,35,80,150,260,420]),60,cost])
# receivables: one per customer-month aggregate sample invoices
rows=[]
for i,c in enumerate(customers):
    for m in range(4,10):
        amt=random.randint(40000,220000); paid=amt if m<7 else random.choice([0,amt//2,amt])
        due=date(2026,m,28)+timedelta(days=30)
        rows.append([f"INV-{2000+i*10+m}",c,due.isoformat(),amt,paid])
with open("data/receivables.csv","w",newline="") as f:
    w=csv.writer(f); w.writerow(["invoice","customer","due_date","amount","paid"]); w.writerows(rows)
print(len(sales),len(rows))
