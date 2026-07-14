"""
Auto-tag Manual Determined Theme for all rows in bertopic_doc_topics.csv.

Rules (in priority order):
  1. User's manual tag → kept unchanged
  2. Rows with Topic 0-30 → assigned via topic-to-theme map
  3. Topic -1 rows → assigned via row-index lookup (classified from reading each sentence)

Themes used (consistent with user's labels):
  - Adoption resistance
  - IRT framework / barrier typology
  - Trust, privacy, security
  - Technology anxiety & acceptance
  - Financial inclusion & equity
  - Demographic / age barriers
  - Pandemic context
  - Sentiment & NLP methods
  - MCDM & expert-based methods
"""

import sys, pandas as pd
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')

CSV = Path(r"D:\Research & Publications\review_DigPay-techResistance\results\bertopic_doc_topics.csv")
df  = pd.read_csv(CSV)

# ── Topic-to-theme map ────────────────────────────────────────────────────────
TOPIC_THEME = {
    0:  'Adoption resistance',              # mobile payment, resist, use
    1:  'IRT framework / barrier typology', # wallet inhibitors, IRT
    2:  'Adoption resistance',              # survey methodology (FRP/SEM papers)
    3:  'Financial inclusion & equity',     # fintech, financial services, inclusion
    4:  'Trust, privacy, security',         # trust, privacy, initial trust, security
    5:  'Adoption resistance',              # payment intention, resist
    6:  'Adoption resistance',              # MPS postponement, retail
    7:  'Adoption resistance',              # DPMs, fully adopt, barrier-breakers
    8:  'Sentiment & NLP methods',          # social media, QRIS, Indonesian, BERTopic
    9:  'Technology anxiety & acceptance',  # facial recognition payment
    10: 'IRT framework / barrier typology', # image/value/usage barrier types
    11: 'Adoption resistance',              # nWOM/pWOM, perceived uncertainty
    12: 'IRT framework / barrier typology', # inhibitors, digital payment methods
    13: 'Adoption resistance',              # SEM methodology sentences
    14: 'Technology anxiety & acceptance',  # technology anxiety, acceptance model
    15: 'Adoption resistance',              # valence, consumer inertia
    16: 'MCDM & expert-based methods',     # ISM, MICMAC, PROMETHEE, expert ranking
    17: 'Financial inclusion & equity',     # QRIS, cashless, SMEs, cash
    18: 'Demographic / age barriers',       # women, low income, technology adoption
    19: 'Adoption resistance',              # continuance, continued use
    20: 'IRT framework / barrier typology', # IRT named explicitly
    21: 'Financial inclusion & equity',     # cash, transit access, exclusion
    22: 'Trust, privacy, security',         # contactless, privacy paradox
    23: 'IRT framework / barrier typology', # innovation resistance theory
    24: 'Financial inclusion & equity',     # digital payment, government, policy
    25: 'Adoption resistance',              # unified theory, constructs
    26: 'Financial inclusion & equity',     # policymakers, digital payment
    27: 'Demographic / age barriers',       # India, digital banking, hesitation
    28: 'Pandemic context',                 # COVID-19
    29: 'IRT framework / barrier typology', # IRT clusters, actual use
    30: 'Adoption resistance',              # SEM methodology sentences
}

# ── Manual classifications for -1 outliers (by row index) ────────────────────
# Derived from reading each sentence above
NEG1_THEME = {
    29:  'Adoption resistance',              # P05: Italy/China different behaviors
    36:  'Demographic / age barriers',       # P06: 308 respondents, travel/MPS bookings, hospitality
    43:  'Financial inclusion & equity',     # P07: cashless economies, DPS 2.0, demonetization
    44:  'Financial inclusion & equity',     # P07: DPS 2.0 vs DPS 1.0, cashless/virtual/automated
    46:  'Adoption resistance',              # P07: scope of DPS 2.0 (digital wallets, crypto, FRP, mobile)
    81:  'Adoption resistance',              # P12: switching payment behavior offline→online
    94:  'Pandemic context',                 # P12: COVID-19, online data collection mode
    145: 'Demographic / age barriers',       # P18: barriers on MPS intention, rural Vietnam
    146: 'IRT framework / barrier typology', # P18: functional barriers and psychological barriers
    147: 'Demographic / age barriers',       # P18: 484 rural residents, three provinces Vietnam
    148: 'Demographic / age barriers',       # P18: mountainous/coastal/delta — rural geographic context
    154: 'Demographic / age barriers',       # P18: social perception less relevant in rural contexts
    156: 'Demographic / age barriers',       # P18: user education, culturally sensitive marketing (rural)
    163: 'Adoption resistance',              # P19: hierarchical regression, security/privacy/literacy barriers
    166: 'Adoption resistance',              # P19: publisher note (footer; assigned to parent paper theme)
    174: 'Technology anxiety & acceptance',  # P20: FRP process takes seconds (FRP description)
    176: 'Technology anxiety & acceptance',  # P20: offline stores in China cite FRP
    188: 'Trust, privacy, security',         # P22: initial trust model for m-payment adoption
    193: 'Trust, privacy, security',         # P22: perceived asset specificity insignificant
    201: 'Adoption resistance',              # P25: adopters-accepters vs adopters-resisters, Sweden
    223: 'Adoption resistance',              # P27: neural network ranking SEM predictions (Thailand)
    238: 'Financial inclusion & equity',     # P29: internet usage / digital payments, CEE countries
    242: 'Trust, privacy, security',         # P30: TAM + UTAUT + multidimensional trust
    245: 'Trust, privacy, security',         # P30: performance expectancy, facilitating conditions, trust
    249: 'Financial inclusion & equity',     # P31: Indonesian govt promoting digitalization
    253: 'Adoption resistance',              # P31: factors affecting digital payment adoption, SME restaurants
    257: 'Trust, privacy, security',         # P31: ease-of-use, usefulness, attitude, trust → intention
    258: 'Adoption resistance',              # P31: TAM extended, digital payment adoption, Indonesian SMEs
    266: 'Demographic / age barriers',       # P32: social media marketing, MSME women respondents
    310: 'Demographic / age barriers',       # P37: rural Vietnam, infrastructural + psychological barriers
    312: 'Trust, privacy, security',         # P37: trust, perceived risk, social influence, rural Vietnam
    322: 'Sentiment & NLP methods',          # P38: parallel coding by ChatGPT
    336: 'Technology anxiety & acceptance',  # P40: future use FRP (mobile + POS)
    340: 'Technology anxiety & acceptance',  # P40: SEM to evaluate FRP determinants
    368: 'Adoption resistance',              # P44: adopters-accepters vs adopters-resisters, Sweden, cashless
}

# ── Apply tags ────────────────────────────────────────────────────────────────
changes = 0
for idx, row in df.iterrows():
    # Skip if user has already set a theme (handle NaN correctly)
    val = row.get('Manual Determined Theme', '')
    existing = '' if pd.isnull(val) else str(val).strip()
    if existing:
        continue

    topic = int(row['Topic'])
    if topic >= 0:
        theme = TOPIC_THEME.get(topic, 'Adoption resistance')
    else:
        theme = NEG1_THEME.get(idx, None)
        if theme is None:
            theme = 'Adoption resistance'   # safe default for any uncaught -1

    df.at[idx, 'Manual Determined Theme'] = theme
    changes += 1

df.to_csv(CSV, index=False, encoding='utf-8-sig')

# ── Summary ───────────────────────────────────────────────────────────────────
print(f'Tagged {changes} rows (user tags preserved).\n')
print('=== Theme distribution ===')
counts = df['Manual Determined Theme'].value_counts()
for theme, n in counts.items():
    print(f'  {n:3d}  {theme}')

print(f'\nTotal rows: {len(df)}  |  Untagged: {df["Manual Determined Theme"].isna().sum()}')
