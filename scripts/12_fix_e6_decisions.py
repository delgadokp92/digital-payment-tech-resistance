"""
Manual content decisions for all 38 papers the auto-classifier marked YES from E6 re-screen.
7 genuine YES; 31 corrected back to E1/E2/E3/E4.

YES papers (consumer-facing resistance/barriers as primary focus):
 [01] Assessing Inhibitors to Digital Payment Adoption: MCDM
 [03] Driving Digital Payment Adoption: Key Barriers for SMEs (IRT/QRIS, Indonesia)
 [05] Inhibitors and facilitators for mobile payment adoption in Australia
 [11] Facial recognition online business: customer adoption (IRT)
 [13] Exploring Mobile Wallets Among People in Age Group 40-80 (qualitative)
 [26] Digital Wallets & Financial Inclusion, Students, Lima Peru
 [30] User Sentiments & Adoption Barriers E-Wallet BERTopic Indonesia

All others: E1 (adoption-only), E2 (technical), E3 (supply/systemic), E4 (wrong domain)
"""
import sys
from openpyxl import load_workbook
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')

XLSX = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\eligibility_review.xlsx")
wb   = load_workbook(XLSX)
ws   = wb['Eligibility']

eh = {c.value: c.column for c in ws[1]}
COL_TITLE = eh['title']
COL_ELIG  = eh['eligible']
COL_EXCL  = eh['exclusion_reason']
COL_NOTES = eh.get('notes')

def norm(s):
    return str(s or '').lower().strip()

# Map: unique title fragment (lowercase) -> (eligible, code, reason)
DECISIONS = {
    # ── TRUE YES ──────────────────────────────────────────────────────────────
    'assessing inhibitors to digital payment adoption': (
        'yes', None,
        '[Re-screened E6 -> YES] MCDM on consumer inhibitors to digital payment adoption'
    ),
    'driving digital payment adoption: addressing key barriers for smes': (
        'yes', None,
        '[Re-screened E6 -> YES] IRT framework; QRIS barriers for SMEs in Bandung Indonesia'
    ),
    'inhibitors and facilitators for mobile payment adoption in australia': (
        'yes', None,
        '[Re-screened E6 -> YES] Explicit inhibitors focus; mobile payment in Australia; early foundational paper'
    ),
    'use of facial recognition for online business with the perspective': (
        'yes', None,
        '[Re-screened E6 -> YES] IRT + privacy-trust model; customer resistance to facial recognition payment'
    ),
    'exploring the adoption of mobile wallets among people in age group 40': (
        'yes', None,
        '[Re-screened E6 -> YES] Qualitative; security + psychological barriers for 40-80 age group'
    ),
    'role of digital wallets in the financial inclusion of employed students': (
        'yes', None,
        '[Re-screened E6 -> YES] Consumer barriers (fraud, cost, distrust) to digital wallet adoption; Peru students'
    ),
    'exploring user sentiments and adoption barriers in e-wallet services': (
        'yes', None,
        '[Re-screened E6 -> YES] BERTopic on Play Store reviews; e-wallet adoption barriers Indonesia'
    ),

    # ── E1: Adoption-only framing ─────────────────────────────────────────────
    'mobile payment as a trend: impetus and barriers': (
        'no', 'E1',
        '[Re-screened E6 -> E1] Trend/diffusion analysis; barriers mentioned peripherally; adoption framing'
    ),
    'drivers and barriers in the acceptance of mobile payment in china': (
        'no', 'E1',
        '[Re-screened E6 -> E1] UTAUT + cost/risk; acceptance/adoption primary; resistance secondary'
    ),
    'driving factors and barriers in the adoption of fintech payment gateways': (
        'no', 'E1',
        '[Re-screened E6 -> E1] Adoption factors for payment gateways; no resistance theory applied'
    ),
    'evaluating the usability and sustainability of mobile payments: a malaysian': (
        'no', 'E1',
        '[Re-screened E6 -> E1] IS Success model; usability/quality factors for adoption; not resistance-primary'
    ),
    'factors affecting the use of a south african payment and reward': (
        'no', 'E1',
        '[Re-screened E6 -> E1] Factors affecting app use; adoption framing; Google reviews of Zapper'
    ),
    'building a conceptual framework for mobile transaction in saudi arabia': (
        'no', 'E1',
        '[Re-screened E6 -> E1] Adoption/acceptance conceptual framework; no resistance theory'
    ),

    # ── E2: Technical / engineering ───────────────────────────────────────────
    'blockchain-based decentralized privacy-preserving mobile payment scheme': (
        'no', 'E2',
        '[Re-screened E6 -> E2] Technical blockchain scheme design; security not consumer resistance'
    ),
    'secure cloud-based payment model for m-commerce': (
        'no', 'E2',
        '[Re-screened E6 -> E2] Technical service-oriented architecture design for secure m-payment'
    ),
    'using the same payword chains of a single account from multiple devices': (
        'no', 'E2',
        '[Re-screened E6 -> E2] Technical cryptographic payment scheme'
    ),
    'transactions in the wild: a secure, offline architecture for ad-hoc': (
        'no', 'E2',
        '[Re-screened E6 -> E2] Technical offline mobile payment architecture (Bluetooth)'
    ),
    'internet of secure elements: a new direction for secure elements use in 6g': (
        'no', 'E2',
        '[Re-screened E6 -> E2] IoT/6G secure elements; technology infrastructure paper'
    ),
    'enhancing node reliability in opportunistic networks through blockchain': (
        'no', 'E2',
        '[Re-screened E6 -> E2] Blockchain + opportunistic networks; technical architecture'
    ),
    'securing bluetooth-based payment system using honeypot': (
        'no', 'E2',
        '[Re-screened E6 -> E2] Network security honeypot; technical paper'
    ),
    'lowering financial inclusion barriers with a blockchain-based capital transfer': (
        'no', 'E2',
        '[Re-screened E6 -> E2] Blockchain capital transfer system; technical design'
    ),
    'a classification approach to upi transaction efficiency': (
        'no', 'E2',
        '[Re-screened E6 -> E2] ML classification of UPI transactions; technical method paper'
    ),
    'security framework for addressing the issues of trust on mobile financial': (
        'no', 'E2',
        '[Re-screened E6 -> E2] Security framework design; technical goal despite trust motivation'
    ),
    'simplified micropayment mechanism to eliminate the risk of double payment': (
        'no', 'E2',
        '[Re-screened E6 -> E2] Technical micropayment protocol design'
    ),
    'enhancing classifier performance for credit card fraud detection': (
        'no', 'E2',
        '[Re-screened E6 -> E2] ML fraud detection; credit card security; not digital payment resistance'
    ),
    'stop unauthorized access to your smart devices': (
        'no', 'E2',
        '[Re-screened E6 -> E2] Smart device security (lock screen); not digital payment resistance'
    ),

    # ── E3: Supply-side / merchant / systemic ─────────────────────────────────
    'acceptance towards digital payments and improvements in cashless payment ecosystem': (
        'no', 'E3',
        '[Re-screened E6 -> E3] Government Digital India programme; systemic cashless policy perspective'
    ),
    'mobile payment applications: an exploratory analysis of the italian diffusion': (
        'no', 'E3',
        '[Re-screened E6 -> E3] Market size estimation and diffusion drivers; supply/market perspective'
    ),
    'enhancing mobile wallet usability through developer guidelines': (
        'no', 'E3',
        '[Re-screened E6 -> E3] Developer guidelines for usability; supply/design perspective'
    ),
    'third-party payment problems and countermeasures': (
        'no', 'E3',
        '[Re-screened E6 -> E3] Third-party payment systemic issues; supply/operational perspective'
    ),
    'payment solutions and habits in the context of financial exclusion': (
        'no', 'E3',
        '[Re-screened E6 -> E3] Systemic financial exclusion; not individual consumer resistance focus'
    ),
    'exploring the barriers to digital financial inclusion amongst businesses in the informal': (
        'no', 'E3',
        '[Re-screened E6 -> E3] Informal sector businesses (supply/B2B); not consumer resistance'
    ),
    'exploring pathways of digital financial inclusion to improve women': (
        'no', 'E3',
        '[Re-screened E6 -> E3] Systemic financial inclusion; equity/gender policy perspective'
    ),

    # ── E4: Wrong domain / too broad ──────────────────────────────────────────
    'fintech and mobile payments in transition: an analysis of adoption challenges': (
        'no', 'E4',
        '[Re-screened E6 -> E4] Broad fintech market analysis; no consumer resistance construct'
    ),
    'a conceptual model for customer lock-in effect in electronic business': (
        'no', 'E4',
        '[Re-screened E6 -> E4] E-commerce lock-in model; not digital payment resistance focus'
    ),
    'e-banking: issues and challenges': (
        'no', 'E4',
        '[Re-screened E6 -> E4] Broad e-banking survey; not consumer digital payment resistance'
    ),
    'framing the digital complexity economy': (
        'no', 'E4',
        '[Re-screened E6 -> E4] Macro African digital economy keynote; too broad'
    ),
    'electric vehicles charging stations and payment': (
        'no', 'E4',
        '[Re-screened E6 -> E4] EV charging domain; not digital payment resistance'
    ),
}

changes = []
for row in range(2, ws.max_row + 1):
    notes = str(ws.cell(row=row, column=COL_NOTES).value or '')
    if '[Re-screened from E6]' not in notes:
        continue
    title = norm(ws.cell(row=row, column=COL_TITLE).value)
    for frag, (elig, code, note_text) in DECISIONS.items():
        if frag in title:
            ws.cell(row=row, column=COL_ELIG).value  = elig
            ws.cell(row=row, column=COL_EXCL).value  = code
            ws.cell(row=row, column=COL_NOTES).value = note_text
            changes.append((elig, code or 'YES', title[:70]))
            break
    else:
        # No match found — flag for review
        changes.append(('?UNMATCHED', '', title[:70]))

wb.save(XLSX)

import pandas as pd
df  = pd.read_excel(XLSX, sheet_name='Eligibility')
yes = (df['eligible'].astype(str).str.lower() == 'yes').sum()

print(f"Updated {len(changes)} re-screened papers.\n")
yes_new = [c for c in changes if c[0] == 'yes']
others  = [c for c in changes if c[0] != 'yes']

print(f"=== NEWLY INCLUDED ({len(yes_new)} papers) ===")
for e, code, t in yes_new:
    print(f"  YES: {t}")

print(f"\n=== KEPT EXCLUDED ({len(others)} papers) ===")
for e, code, t in others:
    print(f"  {code:<4}: {t}")

print(f"\n=== TOTAL ELIGIBLE CORPUS: {yes} papers ===")
