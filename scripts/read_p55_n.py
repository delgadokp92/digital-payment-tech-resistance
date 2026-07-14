"""Search P55 all pages for sample size."""
import sys, fitz, re
from pathlib import Path
sys.stdout.reconfigure(encoding='utf-8')

p = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\pdfs\2025_The Role Of Digital Wallets in the Financial Inclusion of Employed Students at a University in South Lima, 2025.pdf")
doc = fitz.open(str(p))
print(f'Total pages: {len(doc)}')
for i in range(len(doc)):
    text = doc[i].get_text()
    hits = re.findall(r'(?:n\s*=\s*\d+|sample|respondent|participant|\d+\s+(?:respondent|participant|student|encuesta))', text, re.IGNORECASE)
    if hits:
        print(f'Page {i+1}: {hits}')
        # Print surrounding context
        for h in hits:
            idx = text.lower().find(h.lower())
            if idx >= 0:
                print(f'  context: ...{text[max(0,idx-80):idx+80]}...')
doc.close()
