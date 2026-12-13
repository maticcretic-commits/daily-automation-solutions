"""Deterministic fictional sample data for DPDP ROPA + DFD register.

Fictional small NBFC ("Sample NBFC Ltd") — no real personal data.
Writes data/activities.csv, data/flows.csv, data/processors.csv,
data/rights.csv and data/ground_truth.json (independent Python totals
the workbook formulas must reproduce after LibreOffice recalc).
"""
import csv, json
from datetime import date, timedelta
from pathlib import Path

HERE = Path(__file__).parent
DATA = HERE / "data"
DATA.mkdir(exist_ok=True)
AS_OF = date(2026, 12, 13)

# id, activity, department, purpose, data_categories, subjects, lawful_basis,
# sensitivity(1-3), volume_band, retention_months, system, owner, review_due, cross_border
ACT = [
 ("PA-01","Loan application & KYC","Credit","Onboard borrowers, verify identity","Name, PAN, Aadhaar last-4, address, photo","Borrowers","Consent",3,"10k-100k",96,"LOS","Credit Head","2027-03-31","No"),
 ("PA-02","Credit bureau enquiry","Credit","Assess creditworthiness","PAN, loan history, bureau score","Borrowers","Consent",3,"10k-100k",96,"LOS","Credit Head","2027-03-31","No"),
 ("PA-03","Loan disbursement","Operations","Pay sanctioned loans to bank accounts","Name, bank account, IFSC","Borrowers","Contract",3,"10k-100k",96,"Core lending","Ops Head","2027-06-30","No"),
 ("PA-04","EMI collection & NACH mandates","Collections","Collect repayments","Bank account, mandate, payment history","Borrowers","Contract",3,"10k-100k",96,"Collections app","Collections Head","2026-11-30","No"),
 ("PA-05","Collections calling & field visits","Collections","Follow up overdue accounts","Phone, address, overdue amount, visit notes","Borrowers","Legitimate use",2,"1k-10k",60,"Collections app","Collections Head","2027-01-31","No"),
 ("PA-06","WhatsApp/SMS payment reminders","Collections","Send due-date reminders","Phone, name, EMI amount","Borrowers","Consent",2,"10k-100k",36,"Messaging gateway","Collections Head","2027-02-28","No"),
 ("PA-07","Employee payroll","HR","Pay salaries, PF/ESI, TDS","PAN, bank account, salary, PF number","Employees","Legal obligation",3,"<1k",96,"HRMS","HR Head","2027-04-30","No"),
 ("PA-08","Recruitment","HR","Hire staff","CV, phone, email, interview notes","Candidates","Consent",1,"<1k",12,"HRMS","HR Head","2026-10-31","No"),
 ("PA-09","CCTV at branches","Admin","Premises security","Video footage","Visitors, employees","Legitimate use",2,"1k-10k",3,"NVR","Admin Head","2027-05-31","No"),
 ("PA-10","Website & lead forms","Marketing","Capture enquiries","Name, phone, email, loan interest","Prospects","Consent",1,"1k-10k",24,"CRM","Marketing Head","2027-03-31","Yes"),
 ("PA-11","Marketing campaigns","Marketing","Promote loan products","Phone, email, product holdings","Customers","Consent",1,"10k-100k",24,"CRM","Marketing Head","2026-12-31","Yes"),
 ("PA-12","Customer grievances","Customer Care","Resolve complaints","Name, account, complaint text, call recording","Customers","Legal obligation",2,"1k-10k",96,"CRM","CC Head","2027-06-30","No"),
 ("PA-13","Fraud monitoring","Risk","Detect application fraud","Device ID, IP, PAN, velocity signals","Applicants","Legitimate use",3,"10k-100k",60,"Fraud tool","Risk Head","2027-01-31","Yes"),
 ("PA-14","Regulatory reporting (RBI returns)","Compliance","File statutory returns","Portfolio aggregates, borrower identifiers","Borrowers","Legal obligation",3,"10k-100k",120,"Reporting tool","Compliance Officer","2027-03-31","No"),
 ("PA-15","Vendor & DSA onboarding","Operations","Appoint sourcing agents","PAN, GST, bank account, agreement","Vendors","Contract",2,"<1k",96,"Vendor portal","Ops Head","2027-06-30","No"),
 ("PA-16","Insurance cross-sell referrals","Marketing","Refer borrowers to insurer","Name, phone, loan amount","","",2,"1k-10k",24,"CRM","Marketing Head","2026-09-30","No"),
 ("PA-17","Data analytics & MIS","Finance","Portfolio dashboards","Aggregated portfolio, branch KPIs","Borrowers","Legitimate use",1,"10k-100k",60,"BI tool","Finance Head","2027-04-30","Yes"),
 ("PA-18","Archived closed-loan records","Operations","Retain closed files for audit","Full loan file","Ex-borrowers","Legal obligation",3,"10k-100k",96,"Archive","Ops Head","2026-08-31","No"),
]

# id, from, to, data, channel, frequency, encrypted, activity_ref
FLOWS = [
 ("DF-01","Borrower","Branch / LOS","KYC documents","In person / upload","Per application","Yes","PA-01"),
 ("DF-02","LOS","Credit bureau","PAN, enquiry request","API (TLS)","Per application","Yes","PA-02"),
 ("DF-03","Credit bureau","LOS","Bureau report & score","API (TLS)","Per application","Yes","PA-02"),
 ("DF-04","Core lending","Bank / NACH sponsor","Mandate & debit files","SFTP","Daily","Yes","PA-04"),
 ("DF-05","Collections app","Messaging gateway","Phone, EMI amount","API (TLS)","Daily","Yes","PA-06"),
 ("DF-06","Messaging gateway","Borrower","Reminder message","WhatsApp/SMS","Daily","Yes","PA-06"),
 ("DF-07","Website form","CRM (cloud, overseas region)","Lead details","HTTPS","Real-time","Yes","PA-10"),
 ("DF-08","LOS","Fraud tool (cloud)","Device, IP, PAN hash","API (TLS)","Real-time","Yes","PA-13"),
 ("DF-09","Core lending","Reporting tool","Portfolio extract","SFTP","Monthly","Yes","PA-14"),
 ("DF-10","CRM","Insurer partner","Name, phone, loan amount","Email attachment","Weekly","No","PA-16"),
 ("DF-11","HRMS","Payroll bank file","Salary credits","SFTP","Monthly","Yes","PA-07"),
 ("DF-12","Branch NVR","Admin office","CCTV footage","LAN","Continuous","No","PA-09"),
 ("DF-13","Core lending","BI tool (cloud)","Portfolio aggregates","API (TLS)","Daily","Yes","PA-17"),
 ("DF-14","Collections app","Field agent phone","Borrower address, overdue","Mobile app sync","Daily","Yes","PA-05"),
]

# name, service, data_shared, dpa_signed, dpa_expiry, sub_processors, location
PROC = [
 ("BureauCo","Credit bureau","PAN, loan history","Yes","2027-06-30","No","India"),
 ("MsgGateway","WhatsApp/SMS gateway","Phone, EMI amount","Yes","2027-01-31","Yes","India"),
 ("CloudCRM","CRM hosting","Leads, complaints","Yes","2026-12-31","Yes","Overseas"),
 ("FraudTool Inc","Fraud scoring","Device, IP, PAN hash","No","","Yes","Overseas"),
 ("Insurer Partner","Insurance referrals","Name, phone, loan amount","No","","No","India"),
 ("HRMS Vendor","HR & payroll SaaS","Employee records","Yes","2027-09-30","Yes","India"),
 ("BI Cloud","Dashboards","Portfolio aggregates","Yes","2027-03-31","Yes","Overseas"),
 ("ArchiveCo","Records storage","Closed loan files","Yes","2026-10-31","No","India"),
]

# id, type, received, status, closed
RIGHTS = [
 ("RR-01","Access","2026-11-02","Closed","2026-11-20"),
 ("RR-02","Correction","2026-11-10","Closed","2026-11-25"),
 ("RR-03","Erasure","2026-11-18","Open",""),
 ("RR-04","Access","2026-11-25","Open",""),
 ("RR-05","Grievance","2026-12-01","Open",""),
 ("RR-06","Correction","2026-12-05","Closed","2026-12-10"),
 ("RR-07","Erasure","2026-10-20","Closed","2026-12-05"),
 ("RR-08","Access","2026-12-08","Open",""),
 ("RR-09","Nomination","2026-12-09","Open",""),
 ("RR-10","Grievance","2026-11-28","Closed","2026-12-08"),
]

def write(name, header, rows):
    with open(DATA / name, "w", newline="") as f:
        w = csv.writer(f); w.writerow(header); w.writerows(rows)

write("activities.csv",
 ["id","activity","department","purpose","data_categories","subjects","lawful_basis",
  "sensitivity","volume_band","retention_months","system","owner","review_due","cross_border"], ACT)
write("flows.csv",
 ["id","from","to","data","channel","frequency","encrypted","activity_ref"], FLOWS)
write("processors.csv",
 ["name","service","data_shared","dpa_signed","dpa_expiry","sub_processors","location"], PROC)
write("rights.csv", ["id","type","received","status","closed"], RIGHTS)

def risk(sens, band):
    vol = {"<1k":1,"1k-10k":2,"10k-100k":3}.get(band,2)
    return sens * vol

gt = {
 "as_of": AS_OF.isoformat(),
 "activities": len(ACT),
 "high_risk": sum(1 for a in ACT if risk(a[7], a[8]) >= 6),
 "missing_basis": sum(1 for a in ACT if not a[6]),
 "review_overdue": sum(1 for a in ACT if date.fromisoformat(a[12]) < AS_OF),
 "cross_border": sum(1 for a in ACT if a[13] == "Yes"),
 "flows": len(FLOWS),
 "flows_unencrypted": sum(1 for f in FLOWS if f[6] == "No"),
 "processors": len(PROC),
 "processors_no_dpa": sum(1 for p in PROC if p[3] != "Yes"),
 "processors_dpa_expired": sum(1 for p in PROC if p[4] and date.fromisoformat(p[4]) < AS_OF),
 "rights_total": len(RIGHTS),
 "rights_open": sum(1 for r in RIGHTS if r[3] == "Open"),
 # SLA: respond within 30 days of receipt; overdue if open past due or closed late
 "rights_overdue": sum(1 for r in RIGHTS
    if (date.fromisoformat(r[4]) if r[4] else AS_OF) > date.fromisoformat(r[2]) + timedelta(days=30)),
}
(DATA / "ground_truth.json").write_text(json.dumps(gt, indent=2))
print(gt)
