"""Seeded fictional annual-report excerpts for the Bank Digitalization Index demo.

36 fictional banks, FY2025-26 excerpts. Each bank has a latent digital
maturity; keyword mentions per dimension are drawn around it, then rendered
as report-style sentences so generate.py must do real text mining to recover
the scores. Deterministic (seed 20261216).
"""
import csv, json, random
from pathlib import Path

HERE = Path(__file__).parent
DATA = HERE / "data"

DIMENSIONS = {
    "Mobile banking": ["mobile app", "mobile banking", "smartphone"],
    "Digital payments": ["upi", "digital payments", "instant payments", "qr payments"],
    "AI & automation": ["artificial intelligence", "machine learning", "chatbot", "automation"],
    "Cloud & APIs": ["cloud", "api", "open banking", "microservices"],
    "Cybersecurity": ["cybersecurity", "fraud detection", "multi-factor", "encryption"],
    "Data & analytics": ["data analytics", "big data", "predictive", "dashboard"],
    "Fintech partnerships": ["fintech", "partnership", "ecosystem", "startup"],
    "Digital onboarding": ["digital onboarding", "e-kyc", "video kyc", "paperless"],
}
TYPES = ["Large private", "Public sector", "Small finance", "Foreign", "Co-operative"]
NAMES = ["Aravalli","Brahmaputra","Chambal","Damodar","Godavari","Hooghly","Indravati",
 "Jhelum","Kaveri","Krishna","Mahanadi","Narmada","Pennar","Sabarmati","Sutlej","Tapti",
 "Tungabhadra","Vaigai","Wardha","Yamuna","Betwa","Chenab","Ganga","Hindon","Kosi",
 "Luni","Mandovi","Netravati","Palar","Ravi","Sharavati","Teesta","Ulhas","Vaitarna",
 "Wainganga","Zuari"]
FILLER = ("The bank continued to focus on prudent lending, deposit mobilisation and "
 "asset quality during the year. Branch operations were reviewed quarterly and "
 "credit appraisal standards were tightened. Treasury income remained stable while "
 "operating expenses were contained through disciplined cost management. ")

def main():
    rng = random.Random(20261216)
    DATA.mkdir(exist_ok=True)
    rows = []
    for i, name in enumerate(NAMES):
        maturity = rng.betavariate(2.2, 2.2)          # 0..1 latent digital maturity
        bank_type = TYPES[i % len(TYPES)]
        sentences, truth = [], {}
        for dim, keywords in DIMENSIONS.items():
            mentions = max(0, round(rng.gauss(maturity * 14, 2.5)))
            truth[dim] = mentions
            for _ in range(mentions):
                kw = rng.choice(keywords)
                sentences.append(rng.choice([
                    f"Investment in {kw} remained a priority during the year.",
                    f"The bank expanded {kw} across its customer segments.",
                    f"Progress on {kw} was reviewed by the board technology committee.",
                    f"Adoption of {kw} grew steadily among retail customers.",
                ]))
        rng.shuffle(sentences)
        excerpt = FILLER + " ".join(sentences)
        # Pad to a common length with keyword-free filler so per-1,000-word
        # rates stay proportional to mentions (no compositional dilution).
        while len(excerpt.split()) < 650:
            excerpt += " " + FILLER
        rows.append({"bank": f"{name} Bank", "type": bank_type, "year": "FY2025-26",
                     "excerpt": excerpt, **{f"truth_{d}": truth[d] for d in DIMENSIONS}})
    with open(DATA / "reports.csv", "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys())); w.writeheader(); w.writerows(rows)
    with open(DATA / "dictionary.csv", "w", newline="") as f:
        w = csv.writer(f); w.writerow(["dimension", "keywords"])
        for d, kws in DIMENSIONS.items(): w.writerow([d, "; ".join(kws)])
    print(f"{len(rows)} fictional bank excerpts written")

if __name__ == "__main__":
    main()
