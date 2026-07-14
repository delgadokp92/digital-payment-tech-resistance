import sys, re
from pathlib import Path
sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\raw")
bibs = list(BASE.glob("mainsearch_ieee_part*.bib"))
print(f"IEEE bib files: {[b.name for b in bibs]}\n")

# Print keyword lines from first bib file as sample
sample = bibs[0].read_text(encoding='utf-8', errors='replace')
kw_lines = [l.strip() for l in sample.splitlines() if re.match(r'keywords\s*=', l, re.I)]
print(f"Keyword lines in {bibs[0].name} (first 5):")
for l in kw_lines[:5]:
    print(' ', l[:120])

# Check how many entries total have keywords across all files
total_kw = 0
total_entries = 0
for bib in bibs:
    txt = bib.read_text(encoding='utf-8', errors='replace')
    total_entries += txt.count('@')
    total_kw += len(re.findall(r'keywords\s*=', txt, re.I))
print(f"\nTotal BibTeX entries: {total_entries}")
print(f"Entries with keywords: {total_kw}")
