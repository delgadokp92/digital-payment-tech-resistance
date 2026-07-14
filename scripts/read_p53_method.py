"""Read P53 pages 3-4 fully to find sample size."""
import sys, fitz, re
from pathlib import Path
sys.stdout.reconfigure(encoding='utf-8')

p = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\pdfs\2021_The use of facial recognition for online business with the perspective of customer adoption.pdf")
doc = fitz.open(str(p))
for i in [2, 3]:
    text = doc[i].get_text()
    print(f'--- Page {i+1} (full) ---')
    print(text)
    print()
doc.close()

# Also search for N= patterns
print('\n=== N search across all pages ===')
doc = fitz.open(str(p))
for i in range(len(doc)):
    text = doc[i].get_text()
    hits = re.findall(r'(?:n\s*=\s*\d+|sample\s+size|respondent|participant|\d+\s+(?:respondent|participant|response))', text, re.IGNORECASE)
    if hits:
        print(f'Page {i+1}: {hits}')
doc.close()
