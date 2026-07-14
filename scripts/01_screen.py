"""
Phase 2 — Title/Abstract Screening
Combines Scopus CSV + EBSCO BibTeX, scores relevance, outputs pass/fail CSVs.
"""

import pandas as pd
import re

# ── 1. Load Scopus ────────────────────────────────────────────────────────────
scopus = pd.read_csv(
    r"D:\Research & Publications\review_DigPay-techResistance\corpus\raw\mainsearch_scopus.csv"
)

scopus = scopus.rename(columns={
    "Title": "title",
    "Abstract": "abstract",
    "Author Keywords": "keywords",
    "Authors": "authors",
    "Source title": "source",
    "Year": "year",
    "DOI": "doi",
    "Cited by": "citations",
    "Document Type": "doc_type",
})
scopus["source_db"] = "Scopus"

# ── 2. Load EBSCO BibTeX manually (6 records) ────────────────────────────────
ebsco_records = [
    {
        "title": "Consumers' usage of mobile payment systems: an application of the innovation resistance and coping theory on the tourism sector",
        "abstract": "Mobile phone payment is a significant advancement in e-commerce and retailing. Coping theory and innovation resistance theory applied in tourism sector.",
        "authors": "Hameed, Irfan; Akram, Umair; Ashraf, Arif",
        "source": "Kybernetes",
        "year": 2025,
        "doi": "",
        "citations": 0,
        "doc_type": "Article",
        "keywords": "Mobile commerce; Tourism; Payment systems; Innovation resistance",
        "source_db": "EBSCO",
    },
    {
        "title": "EXPLORING THE INTENTION AND RESISTANCE OF THE CUSTOMER IN ADOPTING THE TECHNOLOGY INNOVATION: A QUALITATIVE STUDY ON THE NFC-BASED MOBILE PAYMENT",
        "abstract": "Preliminary result suggests existence of three intention and six resistance factors including value barrier, usage barrier, tradition barrier, risk barrier, image barrier influencing NFC mobile payment adoption.",
        "authors": "Pitari, Diananda Fitri; Gayatri, Gita; Furinto, Asnan; Assauri, Sofjan",
        "source": "ASEAN Marketing Journal",
        "year": 2020,
        "doi": "",
        "citations": 0,
        "doc_type": "Article",
        "keywords": "",
        "source_db": "EBSCO",
    },
    {
        "title": "I Am too old for this! Barriers contributing to the non-adoption of mobile payment",
        "abstract": "Investigates functional, psychological and risk barriers resulting in elderlies resistance towards mobile payment services. Stickiness to cash examined as moderator.",
        "authors": "Cham, Tat-Huei; Cheah, Jun-Hwa; Cheng, Boon-Liat; Lim, Xin-Jean",
        "source": "International Journal of Bank Marketing",
        "year": 2022,
        "doi": "",
        "citations": 0,
        "doc_type": "Article",
        "keywords": "Mobile commerce; COVID-19; Malaysia; Older people",
        "source_db": "EBSCO",
    },
    {
        "title": "Predicting mobile wallet resistance: A two-staged structural equation modeling-artificial neural network approach",
        "abstract": "Examines inhibitors of m-wallet innovation adoption through innovation resistance theory. Usage, risk, value and tradition barriers have positive effects on m-wallet resistance.",
        "authors": "Leong, Lai-Ying; Hew, Teck-Soon; Ooi, Keng-Boon; Wei, June",
        "source": "International Journal of Information Management",
        "year": 2020,
        "doi": "",
        "citations": 0,
        "doc_type": "Article",
        "keywords": "Artificial neural networks; Innovation adoption; Wallets",
        "source_db": "EBSCO",
    },
]

ebsco = pd.DataFrame(ebsco_records)

# ── 3. Combine and keep shared columns ───────────────────────────────────────
keep = ["title", "abstract", "authors", "source", "year",
        "doi", "citations", "doc_type", "keywords", "source_db"]

df = pd.concat([scopus[keep], ebsco[keep]], ignore_index=True)
print(f"Total combined records: {len(df)}")

# ── 4. Relevance scoring ──────────────────────────────────────────────────────
PAYMENT_TERMS = [
    "digital payment", "mobile payment", "cashless", "contactless payment",
    "e-payment", "electronic payment", "mobile wallet", "m-wallet",
    "nfc payment", "qr payment", "fintech payment", "digital wallet",
]

RESISTANCE_TERMS = [
    "resistance", "non-adoption", "non adoption", "reluctance",
    "rejection", "inhibitor", "barrier", "obstacle", "refusal",
    "avoidance", "distrust", "discontinu", "disadopt",
    "innovation resistance", "technology resistance",
]

def score(row):
    text = " ".join([
        str(row.get("title", "")),
        str(row.get("abstract", "")),
        str(row.get("keywords", "")),
    ]).lower()

    p = sum(1 for t in PAYMENT_TERMS if t in text)
    r = sum(1 for t in RESISTANCE_TERMS if t in text)
    return p, r, p * r  # composite score: 0 means fails one cluster

df[["payment_hits", "resistance_hits", "score"]] = df.apply(
    lambda row: pd.Series(score(row)), axis=1
)

# ── 5. Split pass / fail ──────────────────────────────────────────────────────
df_pass = df[df["score"] > 0].sort_values("score", ascending=False)
df_fail = df[df["score"] == 0]

df_pass.to_csv(
    r"D:\Research & Publications\review_DigPay-techResistance\corpus\screen_pass.csv",
    index=False
)
df_fail.to_csv(
    r"D:\Research & Publications\review_DigPay-techResistance\corpus\screen_fail.csv",
    index=False
)

print(f"\nScreen PASS : {len(df_pass)}")
print(f"Screen FAIL : {len(df_fail)}")
print(f"\nTop 10 by score:")
print(df_pass[["title", "year", "source", "score"]].head(10).to_string(index=False))
