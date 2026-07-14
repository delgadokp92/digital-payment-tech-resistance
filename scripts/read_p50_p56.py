"""
Read PDFs for P50-P56 and extract missing [CHECK] fields.
P52 has no PDF available yet.
"""
import sys, fitz
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\pdfs")

PAPERS = {
    'P50': BASE / '2024_Assessing Inhibitors to Digital Payment Adoption- A Multicriteria Decision-Making Approach.pdf',
    'P51': BASE / '2024_Driving Digital Payment Adoption- Addressing Key Barriers for SMEs.pdf',
    'P53': BASE / '2021_The use of facial recognition for online business with the perspective of customer adoption.pdf',
    'P54': BASE / '2024_Exploring the Adoption of Mobile Wallets Among People in Age Group 40-80.pdf',
    'P55': BASE / '2025_The Role Of Digital Wallets in the Financial Inclusion of Employed Students at a University in South Lima, 2025.pdf',
    'P56': BASE / '2025_Exploring User Sentiments and Adoption Barriers in E-Wallet Services in Indonesia using BERTopic on Play Store Reviews.pdf',
}

CHECKS = {
    'P50': ['Theory Framework', 'Country Context', 'Sample Size'],
    'P51': ['Country Context', 'Method'],
    'P53': ['Country Context', 'Method', 'Sample Size'],
    'P54': ['Theory Framework', 'Country Context', 'Sample Size'],
    'P55': ['Theory Framework', 'Country Context', 'Method', 'Sample Size'],
    'P56': ['Theory Framework', 'Country Context', 'Sample Size'],
}

for pid, path in PAPERS.items():
    print(f'\n{"="*60}')
    print(f'{pid} — NEEDS: {", ".join(CHECKS[pid])}')
    print(f'File: {path.name}')
    print('='*60)
    if not path.exists():
        print('[PDF NOT FOUND]')
        continue
    doc = fitz.open(str(path))
    # Read first 3 pages — enough for abstract, intro, method
    for i in range(min(3, len(doc))):
        text = doc[i].get_text()
        print(f'--- Page {i+1} ---')
        print(text[:2000])
        print()
    doc.close()
