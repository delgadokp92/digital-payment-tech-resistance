import fitz, sys
from pathlib import Path
sys.stdout.reconfigure(encoding='utf-8')
PDF_DIR = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\pdfs")
p45 = list(PDF_DIR.glob("P45_*.pdf"))[0]
doc = fitz.open(str(p45))
# pages 2-5 should have methodology
for i in range(1, min(6, len(doc))):
    t = doc[i].get_text()
    if any(kw in t.lower() for kw in ['respondent','sample','n =','participant','questionnaire','survey']):
        print(f"--- PAGE {i+1} ---")
        print(t[:2000])
