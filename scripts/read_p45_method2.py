import fitz, sys, re
from pathlib import Path
sys.stdout.reconfigure(encoding='utf-8')
PDF_DIR = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\pdfs")
p45 = list(PDF_DIR.glob("P45_*.pdf"))[0]
doc = fitz.open(str(p45))
# Methodology usually page 9-14 in a 36-page paper
for i in range(8, min(16, len(doc))):
    t = doc[i].get_text()
    if any(kw in t.lower() for kw in ['respondent','sample size','n =','participant','questionnaire collected','data collect']):
        print(f"\n=== PAGE {i+1} ===")
        print(t[:2500])
