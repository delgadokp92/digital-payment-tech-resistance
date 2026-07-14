"""Read pages 3-6 of P53 and P55 to find sample sizes."""
import sys, fitz
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')

PDFS = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\pdfs")

for pid, fname, pages in [
    ('P53', '2021_The use of facial recognition for online business with the perspective of customer adoption.pdf', range(3, 7)),
    ('P55', '2025_The Role Of Digital Wallets in the Financial Inclusion of Employed Students at a University in South Lima, 2025.pdf', range(3, 7)),
]:
    path = PDFS / fname
    doc = fitz.open(str(path))
    print(f'\n{"="*60}\n{pid} — pages {pages.start+1} to {pages.stop}\n{"="*60}')
    for i in pages:
        if i >= len(doc):
            break
        text = doc[i].get_text()
        print(f'--- Page {i+1} ---')
        print(text[:2500])
        print()
    doc.close()
