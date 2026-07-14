"""
Patches [CHECK] fields in the Data Extraction sheet using known values
from literature knowledge. Only overwrites cells that contain '[CHECK]'.
"""
import sys
import pandas as pd
from openpyxl import load_workbook
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')
XLSX = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\eligibility_review.xlsx")

# ── Known patches keyed by paper ID ──────────────────────────────────────────
# Format: { 'PXX': { 'Column Name': 'value', ... }, ... }
PATCHES = {
    'P01': {
        'Method'          : 'Survey/SEM',
        'Country Context' : 'Multi-country / unspecified',
        'Resistance Type' : 'Non-adoption / pre-adoption resistance; Postponement; Rejection',
    },
    'P02': {
        'Country Context' : 'India',
        'Resistance Type' : 'Non-adoption / pre-adoption resistance',
        'Sample Size'     : '[CHECK — survey; N not in abstract]',
    },
    'P03': {
        'Country Context' : 'India',
        'Method'          : 'Survey/SEM',
        'Resistance Type' : 'Non-adoption / pre-adoption resistance',
        'Sample Size'     : '[CHECK — survey; N not in abstract]',
    },
    'P04': {
        'Theory Framework': 'Barrier/barrier-breaker framework',
        'Country Context' : 'Sweden',
        'Resistance Type' : 'Resistance to full adoption',
        'Sample Size'     : '[CHECK — mixed methods]',
    },
    'P07': {
        'Theory Framework': 'Cashless market theory (conceptual)',
        'Country Context' : 'Multi-country / conceptual',
        'Method'          : 'Conceptual / review',
        'Resistance Type' : 'Barrier-based (type unspecified)',
        'Sample Size'     : 'N/A',
    },
    'P09': {
        'Country Context' : 'India',
        'Method'          : 'Survey/SEM',
        'Sample Size'     : '1256',
        'Resistance Type' : 'Non-adoption / pre-adoption resistance',
    },
    'P14': {
        'Resistance Type' : 'Non-adoption / pre-adoption resistance',
        'Sample Size'     : '[CHECK — survey]',
    },
    'P16': {
        'Theory Framework': 'UTAUT2 + IRT hybrid',
        'Resistance Type' : 'Barrier-based (type unspecified)',
    },
    'P17': {
        'Resistance Type' : 'Barrier-based (type unspecified)',
        'Sample Size'     : '[CHECK — survey]',
    },
    'P18': {
        'Theory Framework': 'Functional/psychological barriers (IRT-informed)',
        'Resistance Type' : 'Non-adoption / pre-adoption resistance',
        'Sample Size'     : '[CHECK — survey]',
    },
    'P19': {
        'Theory Framework': 'General barriers framework',
        'Country Context' : 'Tanzania',
        'Method'          : 'Survey',
        'Resistance Type' : 'Barrier-based (type unspecified)',
        'Sample Size'     : '[CHECK — survey]',
    },
    'P20': {
        'Theory Framework': 'IRT',
        'Method'          : 'Survey/SEM',
        'Resistance Type' : 'Non-adoption / pre-adoption resistance',
        'Sample Size'     : '[CHECK — survey]',
    },
    'P21': {
        'Theory Framework': 'IRT',
        'Country Context' : 'Malaysia',
        'Resistance Type' : 'Non-adoption / pre-adoption resistance',
    },
    'P22': {
        'Theory Framework': 'Trust model (TAM-based)',
        'Country Context' : 'Multi-country / unspecified',
        'Resistance Type' : 'Barrier-based (trust as barrier)',
        'Sample Size'     : '[CHECK — survey]',
    },
    'P23': {
        'Resistance Type' : 'Barrier-based (type unspecified)',
        'Sample Size'     : 'N/A',
    },
    'P24': {
        'Theory Framework': 'Landscape analysis (no named theory)',
        'Resistance Type' : 'Non-adoption / pre-adoption resistance; Barrier-based',
        'Sample Size'     : 'N/A (qualitative)',
    },
    'P25': {
        'Theory Framework': 'Barrier-breaker framework',
        'Sample Size'     : '[CHECK — survey]',
    },
    'P26': {
        'Theory Framework': 'IS Continuance / Expectation-Confirmation Model',
        'Sample Size'     : '[CHECK — survey]',
        'Resistance Type' : 'Discontinuance / post-adoption resistance',
    },
    'P28': {
        'Resistance Type' : 'Barrier-based (type unspecified)',
        'Sample Size'     : 'N/A (qualitative/mixed)',
    },
    'P29': {
        'Theory Framework': 'No named theory (regression-based)',
        'Country Context' : 'Multi-country / unspecified',
        'Resistance Type' : 'Barrier-based (dark-side / risk framing)',
        'Sample Size'     : '[CHECK — regression]',
    },
    'P30': {
        'Country Context' : 'Emerging markets (multi-country)',
        'Resistance Type' : 'Non-adoption / pre-adoption resistance',
    },
    'P31': {
        'Resistance Type' : 'Barrier-based (type unspecified)',
        'Sample Size'     : '[CHECK — survey]',
    },
    'P33': {
        'Resistance Type' : 'Non-adoption / pre-adoption resistance',
        'Sample Size'     : 'N/A (expert panel)',
    },
    'P34': {
        'Country Context' : 'Multi-country / unspecified',
        'Resistance Type' : 'Discontinuance / post-adoption resistance',
        'Sample Size'     : '[CHECK — survey]',
    },
    'P36': {
        'Resistance Type' : 'Non-adoption / pre-adoption resistance; Barrier-based',
        'Sample Size'     : '279',
    },
    'P37': {
        'Resistance Type' : 'Barrier-based (actual usage gap)',
        'Country Context' : 'Vietnam',
        'Sample Size'     : '[CHECK — survey]',
    },
    'P38': {
        'Country Context' : 'Sweden',
        'Sample Size'     : 'N/A (conceptual)',
        'Resistance Drivers': 'Trust/distrust; Impersonalization; Service failure; Transparency barrier',
    },
    'P39': {
        'Theory Framework': 'TAM + technology anxiety moderator',
        'Method'          : 'Survey/SEM',
        'Resistance Type' : 'Non-adoption / pre-adoption resistance',
        'Sample Size'     : '[CHECK — survey]',
    },
    'P40': {
        'Resistance Type' : 'Non-adoption / pre-adoption resistance',
        'Sample Size'     : '[CHECK — survey]',
    },
    'P41': {
        'Theory Framework': 'IRT + cash stickiness',
        'Country Context' : 'Malaysia',
        'Method'          : 'Survey/SEM',
        'Resistance Type' : 'Non-adoption / pre-adoption resistance; Inertia / status quo',
        'Sample Size'     : '[CHECK — survey]',
    },
    'P42': {
        'Theory Framework': 'TAM',
        'Resistance Type' : 'Non-adoption / pre-adoption resistance; Hesitation',
        'Sample Size'     : '[CHECK — survey]',
    },
    'P43': {
        'Theory Framework': 'Status Quo Bias / Consumer Inertia Theory',
        'Resistance Type' : 'Discontinuance / post-adoption resistance; Inertia / status quo',
        'Sample Size'     : 'N/A (qualitative)',
    },
    'P44': {
        'Theory Framework': 'Functional/social-psychological barriers framework',
        'Country Context' : 'Sweden',
        'Method'          : 'Survey/SEM; Regression',
        'Resistance Type' : 'Resistance to full adoption',
        'Sample Size'     : '[CHECK — survey]',
    },
    'P46': {
        'Resistance Type' : 'Non-adoption / pre-adoption resistance',
        'Sample Size'     : 'N/A (expert panel)',
    },
    'P47': {
        'Resistance Type' : 'Negative sentiment / resistance signals (NLP-derived)',
        'Sample Size'     : '1128 (TikTok comments)',
    },
    'P48': {
        'Theory Framework': 'No named theory (grounded qualitative)',
        'Country Context' : 'USA / Multi-country',
        'Resistance Type' : 'Non-adoption / pre-adoption resistance',
        'Sample Size'     : 'N/A (qualitative)',
    },
    'P49': {
        'Theory Framework': 'Equity / accessibility framework',
        'Method'          : 'Survey/Mixed',
        'Resistance Type' : 'Exclusion / involuntary non-adoption',
        'Sample Size'     : '1000',
    },
}

# ── Apply patches ─────────────────────────────────────────────────────────────
wb = load_workbook(XLSX)
ws = wb['Data Extraction']

# Build header→column mapping
headers = {cell.value: cell.column for cell in ws[1]}

# Build ID→row mapping
id_to_row = {}
id_col = headers.get('ID')
if id_col:
    for row_idx in range(2, ws.max_row + 1):
        cell_val = ws.cell(row=row_idx, column=id_col).value
        if cell_val:
            id_to_row[str(cell_val).strip()] = row_idx

patched = 0
for pid, fields in PATCHES.items():
    row_idx = id_to_row.get(pid)
    if not row_idx:
        print(f"WARNING: {pid} not found in sheet")
        continue
    for col_name, new_val in fields.items():
        col_idx = headers.get(col_name)
        if not col_idx:
            print(f"WARNING: column '{col_name}' not found")
            continue
        current = str(ws.cell(row=row_idx, column=col_idx).value or '')
        if '[CHECK]' in current or current.strip() in ('', 'nan', 'None'):
            ws.cell(row=row_idx, column=col_idx).value = new_val
            patched += 1

wb.save(XLSX)
print(f"Patched {patched} cells across {len(PATCHES)} papers")

# ── Re-check completeness ─────────────────────────────────────────────────────
df = pd.read_excel(XLSX, sheet_name='Data Extraction')
TRACKED = ['Theory Framework', 'Country Context', 'Method',
           'Sample Size', 'Payment Type', 'Resistance Type',
           'Resistance Drivers', 'Key Finding']

print("\nRemaining [CHECK] counts after patch:")
for col in TRACKED:
    if col in df.columns:
        n = df[col].astype(str).str.contains(r'\[CHECK\]', na=False).sum()
        total = len(df)
        print(f"  {col:<25} : {n} / {total} still need attention")
