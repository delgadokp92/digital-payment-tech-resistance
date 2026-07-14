import fitz, re, sys
from pathlib import Path
sys.stdout.reconfigure(encoding='utf-8')
PDF_DIR = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\pdfs")

for pid in ['P39', 'P48']:
    matches = list(PDF_DIR.glob(f"{pid}_*.pdf"))
    if not matches:
        print(f"{pid}: no PDF"); continue
    doc = fitz.open(str(matches[0]))
    print(f"\n{'='*60}\n{pid} — {matches[0].name[:60]}")
    # read all pages (short papers ~8-10 pages)
    for i in range(len(doc)):
        t = doc[i].get_text()
        print(f"\n--- PAGE {i+1} ---\n{t[:2000]}")
