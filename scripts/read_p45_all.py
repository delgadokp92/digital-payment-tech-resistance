import fitz, sys
from pathlib import Path
sys.stdout.reconfigure(encoding='utf-8')
PDF_DIR = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\pdfs")
p45 = list(PDF_DIR.glob("P45_*.pdf"))[0]
doc = fitz.open(str(p45))
print(f"Total pages: {len(doc)}")
for i in range(min(8, len(doc))):
    t = doc[i].get_text()
    print(f"\n=== PAGE {i+1} ===")
    print(t[:1500])
