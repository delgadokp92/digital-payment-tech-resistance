import fitz, re, sys
from pathlib import Path
sys.stdout.reconfigure(encoding='utf-8')
PDF_DIR = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\pdfs")

for pid in ['P31', 'P39', 'P47', 'P48']:
    matches = list(PDF_DIR.glob(f"{pid}_*.pdf"))
    if not matches:
        print(f"{pid}: no PDF found"); continue
    doc = fitz.open(str(matches[0]))
    print(f"\n{'='*60}")
    print(f"{pid} — {matches[0].name[:60]}")
    # First 2 pages + scan pages 2-8 for N
    text_all = ''.join(doc[i].get_text() for i in range(min(8, len(doc))))
    # print first page for context
    print(doc[0].get_text()[:1500])
    # find N
    N_RE = re.compile(r'(\d{2,4})\s+(?:valid\s+)?(?:respondents?|participants?|responses?|users?|consumers?|samples?|questionnaires?|comments?|posts?)', re.IGNORECASE)
    N2   = re.compile(r'n\s*=\s*(\d{2,4})', re.IGNORECASE)
    hits = N_RE.findall(text_all) + N2.findall(text_all)
    hits = [x for x in hits if 10 <= int(x.replace(',','')) <= 99999]
    print(f"\n  N candidates: {hits}")
    # print lines with numbers near keywords
    for line in text_all.split('\n'):
        if any(kw in line.lower() for kw in ['respondent','sample','n =','questionnaire collect','data collect','comment','post']):
            if any(c.isdigit() for c in line):
                print(f"  >> {line.strip()[:120]}")
