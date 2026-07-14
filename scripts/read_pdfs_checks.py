"""
Extract first 3 pages of text from PDFs with remaining [CHECK] fields.
Goal: find country/context and sample size.
"""
import fitz, re, sys
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')

PDF_DIR = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\pdfs")

TARGETS = {
    'P06': 'P06_2021_Factors influencing the adoption postponement of mobile payment services in the hospitality sector during a pandemic.pdf',
    'P18': 'P18_2025_Barriers toward the adoption of mobile payment for Vietnamese consumers in rural areas.pdf',
    'P22': 'P22_2017_Examining the role of initial trust in user adoption of mobile payment services- an empirical investigation.pdf',
    'P23': "P23_2025_Consumers' usage of mobile payment systems- an application of the innovation resistance and coping theory on the tourism sector.pdf",
    'P25': "P25_2024_Barrier-breakers' influence on full-adoption of digital payment methods.pdf",
    'P37': 'P37_2025_Beyond Intention- Understanding Actual Fintech Usage in Rural Vietnam Through Trust and Social Influence.pdf',
    'P41': 'P41_2022_I Am too old for this- Barriers contributing to the non-adoption of mobile payment.pdf',
    'P42': 'P42_2024_Exploring the factors influencing hesitation among textile industry weavers in adopting digital banking services in India.pdf',
    'P44': 'P44_2022_Barriers to bank customers intention to fully adopt digital payment methods.pdf',
    'P45': "P45_2022_Gamified money- exploring the effectiveness of gamification in mobile payment adoption among the silver generation in China.pdf",
}

# patterns to find N and country clues
N_RE = re.compile(
    r'(?:n\s*=\s*|sample\s+(?:of\s+)?|(?:total\s+(?:of\s+)?)?(\d[\d,]+)\s+(?:valid\s+)?'
    r'(?:respondents?|participants?|responses?|users?|consumers?|samples?|questionnaires?))',
    re.IGNORECASE
)
N_RE2 = re.compile(
    r'(\d{2,4})\s+(?:valid\s+)?(?:respondents?|participants?|responses?|users?|consumers?|samples?|questionnaires?)',
    re.IGNORECASE
)
N_RE3 = re.compile(
    r'n\s*=\s*(\d{2,4})',
    re.IGNORECASE
)

for pid, fname in TARGETS.items():
    pdf_path = PDF_DIR / fname
    if not pdf_path.exists():
        # try approximate match
        matches = list(PDF_DIR.glob(f"{pid}_*.pdf"))
        if matches:
            pdf_path = matches[0]
        else:
            print(f"\n{'='*60}\n{pid}: PDF NOT FOUND\n")
            continue

    doc = fitz.open(str(pdf_path))
    # Read pages 1-4 (pages 0-3 in 0-indexed)
    pages_text = []
    for i in range(min(4, len(doc))):
        pages_text.append(doc[i].get_text())
    text = '\n'.join(pages_text)

    # Find all N candidates
    n_hits = N_RE2.findall(text) + N_RE3.findall(text)
    n_hits = [x for x in n_hits if 10 <= int(x.replace(',','')) <= 9999]

    print(f"\n{'='*70}")
    print(f"{pid} — {fname[:65]}")
    print(f"{'='*70}")
    # Print first 3000 chars (abstract + intro)
    print(text[:3500])
    print(f"\n--- N candidates found: {n_hits} ---")
