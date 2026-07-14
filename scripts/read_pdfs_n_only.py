"""Extract sample size from specific PDFs by reading pages 2-6."""
import fitz, re, sys
from pathlib import Path
sys.stdout.reconfigure(encoding='utf-8')

PDF_DIR = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\pdfs")

TARGETS = {
    'P25': "P25_2024_Barrier-breakers' influence on full-adoption of digital payment methods.pdf",
    'P44': "P44_2022_Barriers to bank customers intention to fully adopt digital payment methods.pdf",
    'P45': "P45_2022_Gamified money- exploring the effectiveness of gamification in mobile payment adoption among the silver generation in China.pdf",
}

N_RE = re.compile(
    r'(\d{2,4})\s+(?:valid\s+)?(?:respondents?|participants?|responses?|users?|consumers?|samples?|questionnaires?|surveys?)',
    re.IGNORECASE
)
N_RE2 = re.compile(r'n\s*=\s*(\d{2,4})', re.IGNORECASE)
N_RE3 = re.compile(r'(?:sample|data)\s+(?:size|of)\s+(?:of\s+)?(\d{2,4})', re.IGNORECASE)

for pid, fname in TARGETS.items():
    pdf_path = PDF_DIR / fname
    if not pdf_path.exists():
        matches = list(PDF_DIR.glob(f"{pid}_*.pdf"))
        pdf_path = matches[0] if matches else None
    if not pdf_path:
        print(f"{pid}: NOT FOUND"); continue

    doc = fitz.open(str(pdf_path))
    # Read pages 2-7 (method section usually there)
    pages_text = []
    for i in range(min(1, len(doc)), min(8, len(doc))):
        pages_text.append(doc[i].get_text())
    text = '\n'.join(pages_text)

    n_hits = N_RE.findall(text) + N_RE2.findall(text) + N_RE3.findall(text)
    n_hits = [x for x in n_hits if 10 <= int(x.replace(',','')) <= 9999]

    print(f"\n{'='*60}")
    print(f"{pid} N candidates: {n_hits}")
    # Print methodology-looking snippets
    for kw in ['respondent', 'participant', 'sample', 'n =', 'N =', 'questionnaire', 'survey']:
        for line in text.split('\n'):
            if kw.lower() in line.lower() and any(c.isdigit() for c in line):
                print(f"  [{kw}] {line.strip()[:120]}")
