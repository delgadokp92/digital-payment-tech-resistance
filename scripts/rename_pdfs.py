"""
Renames corpus/pdfs/*.pdf files from YYYY_<title>.pdf to PXX_YYYY_<title>.pdf
by matching against the Data Extraction sheet in eligibility_review.xlsx.
"""
import re, sys, os
import pandas as pd
from pathlib import Path
from difflib import SequenceMatcher

sys.stdout.reconfigure(encoding='utf-8')

PDF_DIR = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\pdfs")
XLSX    = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\eligibility_review.xlsx")

df = pd.read_excel(XLSX, sheet_name='Data Extraction')

def normalise(s):
    s = str(s).lower()
    s = re.sub(r'[^a-z0-9\s]', ' ', s)
    return re.sub(r'\s+', ' ', s).strip()

# Build lookup: (year, norm_title) -> PID
papers = []
for _, r in df.iterrows():
    papers.append({
        'pid'   : str(r['ID']).strip(),
        'year'  : str(r['Year']).strip()[:4],
        'title' : str(r['Title']),
        'norm'  : normalise(r['Title']),
    })

pdfs = sorted(PDF_DIR.glob('*.pdf'))

matched   = {}
unmatched = []

for pdf in pdfs:
    stem = pdf.stem  # e.g. "2022_Barriers to bank customers..."
    # skip already-prefixed files
    if re.match(r'^P\d+_', stem):
        matched[pdf.name] = ('already prefixed', stem)
        continue

    year_m = re.match(r'^(\d{4})_(.+)$', stem)
    file_year  = year_m.group(1) if year_m else ''
    file_title = year_m.group(2) if year_m else stem
    file_norm  = normalise(file_title)

    best_pid, best_score = None, 0.0

    for p in papers:
        # boost if year matches
        year_bonus = 0.1 if p['year'] == file_year else 0.0
        # similarity ratio on normalised titles
        ratio = SequenceMatcher(None, file_norm, p['norm']).ratio() + year_bonus
        if ratio > best_score:
            best_score = ratio
            best_pid   = p['pid']

    if best_score >= 0.55:
        matched[pdf.name] = (best_pid, best_score)
    else:
        unmatched.append((pdf.name, best_score, best_pid))

# ── Rename matched files ──────────────────────────────────────────────────────
print("=== MATCHED AND RENAMED ===")
for fname, (pid, score) in sorted(matched.items()):
    if pid == 'already prefixed':
        print(f"  [SKIP] {fname}")
        continue
    pdf = PDF_DIR / fname
    new_name = f"{pid}_{fname}"
    new_path = PDF_DIR / new_name
    os.rename(pdf, new_path)
    score_str = f"{score:.2f}" if isinstance(score, float) else score
    print(f"  {pid} ({score_str}) → {new_name[:80]}")

print(f"\n=== UNMATCHED (score < 0.55) ===")
if unmatched:
    for fname, score, best_pid in unmatched:
        print(f"  score={score:.2f} best_guess={best_pid} | {fname[:80]}")
else:
    print("  None — all PDFs matched.")

# ── Check which PIDs have no PDF ─────────────────────────────────────────────
renamed = list(PDF_DIR.glob('P*.pdf'))
covered_pids = {re.match(r'^(P\d+)_', f.name).group(1) for f in renamed if re.match(r'^(P\d+)_', f.name)}
all_pids = {p['pid'] for p in papers}
missing  = sorted(all_pids - covered_pids)

print(f"\n=== PIDs WITH NO PDF ({len(missing)}) ===")
for pid in missing:
    p = next(x for x in papers if x['pid'] == pid)
    print(f"  {pid} [{p['year']}] {p['title'][:70]}")
