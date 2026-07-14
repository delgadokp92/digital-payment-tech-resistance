import sys, fitz, re
from pathlib import Path
sys.stdout.reconfigure(encoding='utf-8')

p = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\pdfs\P52_2005_Inhibitors and facilitators for mobile payment adoption in Australia- a preliminary study.pdf")
doc = fitz.open(str(p))
print(f'Total pages: {len(doc)}\n')
for i in range(len(doc)):
    text = doc[i].get_text()
    print(f'--- Page {i+1} ---')
    print(text[:3000])
    print()

# Search for N/sample
print('\n=== N/sample search ===')
doc2 = fitz.open(str(p))
for i in range(len(doc2)):
    text = doc2[i].get_text()
    hits = re.findall(r'(?:n\s*=\s*\d+|\d+\s+(?:respondent|participant|interview|focus group|subject)|sample\s+(?:size|of)\s+\d+)', text, re.IGNORECASE)
    if hits:
        print(f'Page {i+1}: {hits}')
doc2.close()
