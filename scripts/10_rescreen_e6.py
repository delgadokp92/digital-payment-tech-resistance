"""
Step 1: Restore P47 and P48 to YES.
Step 2: Re-screen all E6 papers on content criteria (E1-E4, E7).
        E6 is no longer a standalone exclusion criterion.
"""
import re, sys
import pandas as pd
from openpyxl import load_workbook
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')

XLSX = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\eligibility_review.xlsx")
wb   = load_workbook(XLSX)
ws_e = wb['Eligibility']
ws_x = wb['Data Extraction']

# ── Column indices ─────────────────────────────────────────────────────────────
eh = {c.value: c.column for c in ws_e[1]}
COL_TITLE  = eh['title']
COL_ELIG   = eh['eligible']
COL_EXCL   = eh['exclusion_reason']
COL_NOTES  = eh.get('notes')
COL_ABS    = eh.get('abstract')
COL_SCORE  = eh.get('score')

xh = {c.value: c.column for c in ws_x[1]}
X_ID    = xh['ID']
X_NOTES = xh['Manual Check Notes']

# ── 1. Restore P47 and P48 ────────────────────────────────────────────────────
RESTORE_FRAGS = {
    'sentiment analysis of tiktok user comments on qris': 'P47',
    'qualitative study of consumer resistance to mobile payments for in-store': 'P48',
}
restored = []
for row in range(2, ws_e.max_row + 1):
    t = str(ws_e.cell(row=row, column=COL_TITLE).value or '').lower()
    for frag, pid in RESTORE_FRAGS.items():
        if frag in t:
            ws_e.cell(row=row, column=COL_ELIG).value  = 'yes'
            ws_e.cell(row=row, column=COL_EXCL).value  = None
            if COL_NOTES:
                ws_e.cell(row=row, column=COL_NOTES).value = f'[{pid}] Restored: E6 criterion removed; content-assessed YES'
            restored.append((pid, t[:65]))

# Restore notes in Data Extraction
for row in range(2, ws_x.max_row + 1):
    pid = str(ws_x.cell(row=row, column=X_ID).value or '').strip()
    if pid == 'P47':
        ws_x.cell(row=row, column=X_NOTES).value = '[NEW — ScienceDirect] E6 criterion removed; paper retained on content basis'
    elif pid == 'P48':
        ws_x.cell(row=row, column=X_NOTES).value = '[NEW — ScienceDirect] E6 criterion removed; paper retained on content basis'

print("=== RESTORED ===")
for pid, t in restored:
    print(f"  {pid}: {t}")

# ── 2. Content keywords for re-screening E6 papers ───────────────────────────
# Resistance / barrier signal patterns
RESISTANCE_PATS = [
    r'\bresist\w*', r'\bbarrier\w*', r'\binhibit\w*', r'\bnon.adopt\w*',
    r'\bdiscontinuanc\w*', r'\bhesita\w*', r'\bopposit\w*', r'\bavoidanc\w*',
    r'\breluct\w*', r'\bconcern\w*', r'\brisk\w*', r'\btrust\w*', r'\bdistrust\w*',
    r'\bprivacy\b', r'\bsecurity concern', r'\bfriction\w*',
    r'\binertia\b', r'\bstatus.quo', r'\bchalleng\w*',
    r'innovation resistance', r'IRT\b', r'push.pull.mooring',
]
# Adoption-only signals (suggests E1 if no resistance present)
ADOPTION_PATS = [
    r'\badoption intention\b', r'\bbehavioral intention\b', r'\btechnology acceptance\b',
    r'\bTAM\b', r'\bUTAUT\b', r'\bperceived usefulness\b', r'\bperceived ease of use\b',
    r'\bwillingness to use\b', r'\bintention to use\b',
]
# Technical signals (E2)
TECHNICAL_PATS = [
    r'\bblockchain\b', r'\bencrypt\w*', r'\bprotocol\b', r'\barchitectur\w*',
    r'\bsmart contract\b', r'\bcryptograph\w*', r'\bsecurity scheme\b',
    r'\bauthenticat\w*', r'\bdeep learning\b', r'\bneural network\b',
    r'\bmachine learning\b', r'\bclassif\w*', r'\bdetect\w*',
    r'\bthroughput\b', r'\blatency\b', r'\bscalabilit\w*', r'\bconsensus\b',
    r'\balgorithm\b', r'\bframework\s+for\s+(?:secure|payment\s+system)',
]
# Supply-side / merchant signals (E3)
SUPPLY_PATS = [
    r'\bmerchant\b', r'\bretailer\b', r'\bbusiness\s+owner', r'\bservice\s+provider',
    r'\bgovernment\b', r'\bpolicy\w*', r'\bregulat\w*', r'\bfinancial\s+institution',
    r'\bbank\s+(?:adopt|implement)', r'\bpayment\s+provider',
]
# Wrong domain (E4)
DOMAIN_PATS = [
    r'\bhealth\w*', r'\bmedical\b', r'\beducati\w*', r'\bagricult\w*',
    r'\bsupply\s+chain\b', r'\biot\b', r'\bsmart\s+city\b', r'\bcloud\s+comput\w*',
]
# Review / meta (E7)
REVIEW_PATS = [
    r'\bsystematic\s+review\b', r'\bbibliometric\b', r'\bmeta.analy\w*',
    r'\bliterature\s+review\b', r'\bscoping\s+review\b',
]

def count_hits(text, patterns):
    t = text.lower()
    return sum(1 for p in patterns if re.search(p, t, re.IGNORECASE))

def classify(title, abstract):
    text = f"{title} {abstract}"
    r_hits  = count_hits(text, RESISTANCE_PATS)
    a_hits  = count_hits(text, ADOPTION_PATS)
    t_hits  = count_hits(text, TECHNICAL_PATS)
    s_hits  = count_hits(text, SUPPLY_PATS)
    d_hits  = count_hits(text, DOMAIN_PATS)
    rv_hits = count_hits(text, REVIEW_PATS)

    if rv_hits >= 1:
        return 'E7', r_hits, a_hits, t_hits, s_hits, d_hits, rv_hits
    if t_hits >= 3:
        return 'E2', r_hits, a_hits, t_hits, s_hits, d_hits, rv_hits
    if d_hits >= 2 and r_hits < 2:
        return 'E4', r_hits, a_hits, t_hits, s_hits, d_hits, rv_hits
    if s_hits >= 2 and r_hits < 2:
        return 'E3', r_hits, a_hits, t_hits, s_hits, d_hits, rv_hits
    if r_hits >= 2:
        return 'YES', r_hits, a_hits, t_hits, s_hits, d_hits, rv_hits
    if a_hits >= 2 and r_hits < 1:
        return 'E1', r_hits, a_hits, t_hits, s_hits, d_hits, rv_hits
    if t_hits >= 1:
        return 'E2', r_hits, a_hits, t_hits, s_hits, d_hits, rv_hits
    # default: adoption-only if mainly adoption signals
    if a_hits >= 1:
        return 'E1', r_hits, a_hits, t_hits, s_hits, d_hits, rv_hits
    return 'E4', r_hits, a_hits, t_hits, s_hits, d_hits, rv_hits

# ── 3. Re-screen E6 rows ──────────────────────────────────────────────────────
results = {'YES': [], 'E1': [], 'E2': [], 'E3': [], 'E4': [], 'E7': []}

for row in range(2, ws_e.max_row + 1):
    excl = str(ws_e.cell(row=row, column=COL_EXCL).value or '').strip()
    if excl != 'E6':
        continue
    title = str(ws_e.cell(row=row, column=COL_TITLE).value or '')
    abstract = str(ws_e.cell(row=row, column=COL_ABS).value or '') if COL_ABS else ''
    code, r, a, t, s, d, rv = classify(title, abstract)

    ws_e.cell(row=row, column=COL_ELIG).value = 'yes' if code == 'YES' else 'no'
    ws_e.cell(row=row, column=COL_EXCL).value = None if code == 'YES' else code
    if COL_NOTES:
        ws_e.cell(row=row, column=COL_NOTES).value = (
            f'[Re-screened from E6] {code} '
            f'(R={r} A={a} T={t} S={s} D={d} Rv={rv})'
        )
    results[code].append((title[:80], r, a, t, s, d))

wb.save(XLSX)

# ── Print summary ─────────────────────────────────────────────────────────────
print(f"\n=== RE-SCREENING RESULTS ({sum(len(v) for v in results.values())} E6 papers) ===")
for code in ['YES', 'E1', 'E2', 'E3', 'E4', 'E7']:
    print(f"\n  {code} ({len(results[code])} papers)")
    for title, r, a, t, s, d in results[code]:
        print(f"    R={r} A={a} T={t} | {title}")

df = pd.read_excel(XLSX, sheet_name='Eligibility')
yes_count = (df['eligible'].astype(str).str.lower() == 'yes').sum()
print(f"\n=== TOTAL ELIGIBLE (after restore + rescreed): {yes_count} ===")
