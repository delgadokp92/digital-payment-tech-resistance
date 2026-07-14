"""
Fills eligibility decisions for unreviewed rows and flags potential
errors in user-reviewed rows. Does NOT overwrite user decisions.
"""
import pandas as pd
from openpyxl import load_workbook
from pathlib import Path

XLSX = (Path(__file__).resolve().parent.parent / "corpus" / "eligibility_review.xlsx")

df = pd.read_excel(XLSX, sheet_name="Eligibility")
df["eligible"]         = df["eligible"].astype(object)
df["exclusion_reason"] = df["exclusion_reason"].astype(object)
df["notes"]            = df["notes"].astype(object)

# ── Decisions for unreviewed rows ─────────────────────────────────────────────
# Format: (partial_title_lowercase, eligible, exclusion_reason)
DECISIONS = [
    # YES
    ("positive and negative word of mouth",                        "yes", ""),
    ("flip that coin",                                             "yes", ""),
    ("dps 2.0",                                                    "yes", ""),
    ("integrated framework for mobile payment in pakistan",        "yes", ""),
    ("barriers toward the adoption of mobile payment for vietnamese", "yes", ""),
    ("perceived barriers to the adoption of digital payments in tanzania", "yes", ""),
    ("exploring the intention and resistance of the customer",     "yes", ""),
    ("examining the role of initial trust in user adoption",       "yes", ""),
    ("barrier-breakers' influence on full-adoption",               "yes", ""),
    ("exploring consumers' discontinuance intention",              "yes", ""),
    ("utaut determinants of cashless payment system adoption in thailand", "yes", ""),
    ("mobile wallet inhibitors: developing a comprehensive theory", "yes", ""),
    ("examining challenges to adopting digital payments in nigeria", "yes", ""),
    ("fintech and contactless payment: help or hindrance",         "yes", ""),
    ("on the edge: bank customers' upcoming resistance",           "yes", ""),
    ("unveiling the influence of technology anxiety on facial recognition payment", "yes", ""),
    ("positive and negative valences, personal innovativeness",    "yes", ""),
    ("i am too old for this",                                      "yes", ""),
    ("hesitation among textile industry weavers",                  "yes", ""),
    ("consumer inertia to continued use of mobile payment",        "yes", ""),
    ("barriers to bank customers' intention to fully adopt",       "yes", ""),
    ("evaluating mobile wallet adoption barriers using fuzzy",     "yes", ""),
    # NO
    ("improving medication availability through mobile wallets",   "no",  "E4"),
    ("barriers to digital payment adoption: micro, small",         "no",  "E3"),
    ("determinants of digital wallet adoption and super app",      "no",  "E7"),
    ("e-grocery supply chain management",                          "no",  "E4"),
    ("development of research on continuous usage intention",      "no",  "E7"),
    ("secure future for upi",                                      "no",  "E2"),
    ("mixed methods utaut2-based approach to understanding unified payments interface", "no", "E1"),
    ("technological transformation of the economy: challenges",    "no",  "E3"),
    ("role of fintech in sustainable healthcare development",      "no",  "E4"),
    ("challenges faced by informal sector entrepreneurs",          "no",  "E3"),
    ("community health worker payment processes",                  "no",  "E4"),
    ("role of government to enhance digital transformation in small service", "no", "E3"),
    ("expanding social health insurance coverage",                 "no",  "E4"),
    ("sbvlc: secure barcode",                                      "no",  "E2"),
    ("role of e-wallets in enhancing business operations",         "no",  "E1"),
    ("using artificial intelligence to predict customer satisfaction with e-payment", "no", "E4"),
    ("how do app users select a free-floating bicycle",            "no",  "E4"),
    ("methodological framework for measuring the level of convenience of transport", "no", "E4"),
    ("using the same payword chains",                              "no",  "E2"),
    ("assessing the adoption of barcode payment systems in nigeria", "no", "E3"),
    ("role of trust in mediating the impact of ease of use and security on e-wallet", "no", "E1"),
    ("hair salons as a promising space to provide hiv",            "no",  "E4"),
    ("differences in how leaders and employees view organizational changes", "no", "E4"),
    ("young generation's mobile payment adoption behavior",        "no",  "E1"),
    ("blockchain mobile wallet with secure offline transactions",  "no",  "E2"),
    ("adoption and use of digital financial services: a meta",     "no",  "E7"),
    ("digital adherence technologies linked to mobile money incentives for medication", "no", "E4"),
    ("inclusivity assessment of digitalizing public transportation", "no", "E4"),
    ("digital financial inclusion: evidence from ukraine",         "no",  "E3"),
    ("how does digital payment affect international trade",        "no",  "E4"),
    ("cashless payment and financial inclusion",                   "no",  "E3"),
    ("barriers in adoption of fintech by street vendors and hawkers", "no", "E3"),
    ("between awareness and action: understanding public participation in waste sorting", "no", "E4"),
    ("generation and prevention of food waste in the german food service", "no", "E4"),
    ("revolutionizing vault security with smart iot",              "no",  "E2"),
    ("what drives or discourages fraud-safe behavior",             "no",  "E4"),
    ("determinants of environmental pollution: evidence from indonesia", "no", "E4"),
    ("systematic prioritization of e-business risks in china west africa", "no", "E4"),
    ("drivers and barriers of mobile payment adoption among msmes: insights from indonesia", "no", "E3"),
    ("digital transformation and public value in sustainable governance", "no", "E3"),
    ("safeguarding the ultra-dense networks",                      "no",  "E2"),
    ("examining the interconnected dynamics of financial knowledge", "no", "E1"),
    ("navigating the challenges of fintech startups in the b2c market", "no", "E3"),
    ("factors affecting tax compliance of enterprises during the covid", "no", "E4"),
    ("facilitators and barriers faced by mobile payment fintechs in the brazilian", "no", "E3"),
    ("research on the impact of the use of digital finance on farmers' happiness", "no", "E3"),
    ("exploiting big data for customer and retailer benefits",     "no",  "E3"),
    ("people with intellectual disability and the digitization",   "no",  "E4"),
    ("impact of administrative burdens in ghana's leap",           "no",  "E4"),
    ("principal component analysis of constraints to digital financial services", "no", "E3"),
    ("enhanced intrusion tolerant system for mobile payment",      "no",  "E2"),
    ("implementation of fingerprint biometrics for secure contactless", "no", "E2"),
    ("exploring user switching intention to central bank digital currency", "no", "E4"),
    ("secure, accurate, and practical narrow-band ranging system", "no",  "E2"),
    ("corporate cash flow transformation and payment space digitalisation", "no", "E3"),
    ("socio-economic determinants and barriers of financial inclusion: evidence from jordan", "no", "E3"),
    ("highly robust approach to nfc authentication",               "no",  "E2"),
    ("revenue generation, collection efficiency, and fiscal sustainability", "no", "E4"),
    ("factors affecting trust and acceptance for blockchain adoption in digital payment", "no", "E1"),
    ("can mobile payment increase household income",               "no",  "E3"),
    ("can digital aid deliver during humanitarian crises",         "no",  "E4"),
    ("financial technologies for the inclusion of informal workers", "no", "E3"),
    ("modeling supply-chain networks with firm-to-firm wire transfers", "no", "E4"),
    ("examining the potential of mobile money-based health insurance", "no", "E4"),
    ("medical data over sound",                                    "no",  "E4"),
    ("impact of multidimensional warning messages on payment security behavior", "no", "E4"),
    ("unlocking the cashless shift: retailers' adoption",          "no",  "E3"),
    ("can we classify cashless payment solution implementations",  "no",  "E3"),
    ("mobile payment service usage: u.s. consumers' motivations", "no",  "E1"),
    ("currency conversion effects",                                "no",  "E4"),
    ("moderating role of structural assurance in the unified theory of acceptance", "no", "E1"),
    ("interlinking fintech and ehealth",                           "no",  "E4"),
    ("spendception",                                               "no",  "E4"),
    ("electronic payment technology and business finance: a randomized", "no", "E3"),
    ("understanding the adoption of mobile wallets amongst rural indian women", "no", "E1"),
    ("digital transformation in vietnam: cashless payment adoption in informal family", "no", "E3"),
    ("central bank digital currency and digital payment instruments: kazakhstan", "no", "E4"),
    ("china's sharing economy of mobility industry",               "no",  "E4"),
    ("connected diagnostics: linking digital rapid diagnostic tests", "no", "E4"),
    ("factors shaping perceptions of the digital euro",            "no",  "E4"),
    ("effect of covid-19 on the electronic payment system: usage level trust", "no", "E1"),
    ("ai-induced anxiety in the assessment of factors influencing the adoption of mobile payment", "no", "E3"),
    ("service-dominant logic as driver of financial inclusion in digital payments", "no", "E3"),
    ("determinants of digital payment adoption among generation z", "no", "E1"),
    ("assessing public transport passenger attitudes towards a dynamic fare", "no", "E4"),
    ("adoption of digital financial transactions: a review",       "no",  "E7"),
    ("role of financial technologies in ensuring the sustainable development of agricultural", "no", "E3"),
    ("formal institutions and financial inclusion: evidence from cross-country", "no", "E3"),
    ("why do people use a mobile wallet? the case of fintech companies in jordan", "no", "E1"),
    ("from transactions to transformations: a bibliometric study", "no",  "E7"),
]

# ── Potential user errors to flag ─────────────────────────────────────────────
FLAGS = [
    ("what makes people actually embrace or shun mobile payment",
     "Marked E7 (review) but appears to be an empirical cross-culture study — verify and consider changing to YES"),
    ("gamified money: exploring the effectiveness of gamification in mobile payment",
     "Marked YES but primary focus is gamification to PROMOTE adoption — consider E1"),
    ("investigating the adoption of digital payment system through an extended technology",
     "Marked YES but uses extended TAM (adoption model) — verify resistance constructs are substantial before keeping YES"),
    ("breaking barriers: investigating technology adoption in micro, small",
     "Marked YES but MSMEs context may be merchant/supply side — verify perspective is consumer-facing, else E3"),
    ("beyond intention: understanding actual fintech usage in rural vietnam",
     "Marked YES but primary focus is actual usage (adoption) via trust — verify resistance constructs before keeping YES"),
    ("landscape analysis of enablers and barriers to digital payments to health workers",
     "Marked YES but payments are made TO health workers (recipient perspective) — verify user/consumer framing, else E3"),
]

# ── Apply decisions ───────────────────────────────────────────────────────────
updated = 0
for idx, row in df.iterrows():
    already_filled = (
        pd.notna(row["eligible"]) and
        str(row["eligible"]).strip() != "" and
        str(row["eligible"]).strip() != "nan"
    )
    if already_filled:
        continue  # skip user decisions

    title_lower = str(row["title"]).lower()
    for partial, elig, excl in DECISIONS:
        if partial in title_lower:
            df.at[idx, "eligible"] = elig
            df.at[idx, "exclusion_reason"] = excl
            updated += 1
            break

# ── Apply flags to notes column ───────────────────────────────────────────────
flagged = 0
for idx, row in df.iterrows():
    title_lower = str(row["title"]).lower()
    for partial, msg in FLAGS:
        if partial in title_lower:
            df.at[idx, "notes"] = f"[REVIEW FLAG] {msg}"
            flagged += 1
            break

# ── Save ─────────────────────────────────────────────────────────────────────
wb = load_workbook(XLSX)
ws = wb["Eligibility"]

headers = {cell.value: cell.column for cell in ws[1]}
elig_col   = headers.get("eligible")
excl_col   = headers.get("exclusion_reason")
notes_col  = headers.get("notes")

for i, (_, row) in enumerate(df.iterrows(), start=2):
    if elig_col:
        ws.cell(row=i, column=elig_col).value  = row["eligible"]  if pd.notna(row["eligible"])  else ""
    if excl_col:
        ws.cell(row=i, column=excl_col).value  = row["exclusion_reason"] if pd.notna(row["exclusion_reason"]) else ""
    if notes_col:
        ws.cell(row=i, column=notes_col).value = row["notes"] if pd.notna(row["notes"]) else ""

wb.save(XLSX)

# ── Summary ───────────────────────────────────────────────────────────────────
yes_total = (df["eligible"].astype(str).str.lower() == "yes").sum()
no_total  = (df["eligible"].astype(str).str.lower() == "no").sum()
unfilled  = df[~df["eligible"].astype(str).str.lower().isin(["yes","no"])].shape[0]

print(f"Rows updated by script : {updated}")
print(f"Flags added            : {flagged}")
print(f"Total YES              : {yes_total}")
print(f"Total NO               : {no_total}")
print(f"Still unfilled         : {unfilled}")
print()
print("=== FLAGGED FOR YOUR REVIEW ===")
for _, msg in FLAGS:
    print(f"  - {msg[:90]}")
