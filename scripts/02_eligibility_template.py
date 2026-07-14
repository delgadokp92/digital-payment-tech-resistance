"""
Generates the manual eligibility review sheet from screen_pass.csv.
Open the output Excel file and fill in the 'eligible' and 'exclusion_reason' columns.
"""

import pandas as pd
from pathlib import Path

df = pd.read_csv(
    (Path(__file__).resolve().parent.parent / "corpus" / "screen_pass.csv")
)

# Keep only columns needed for manual review
cols = ["title", "authors", "year", "source", "doi", "score",
        "payment_hits", "resistance_hits", "abstract"]
df = df[cols].sort_values("score", ascending=False)

# Add blank columns for manual review
df["eligible"] = ""          # fill: yes / no
df["exclusion_reason"] = ""  # fill if no: see codes below

# Add a notes column
df["notes"] = ""

writer = pd.ExcelWriter(
    (Path(__file__).resolve().parent.parent / "corpus" / "eligibility_review.xlsx"),
    engine="openpyxl"
)
df.to_excel(writer, sheet_name="Eligibility", index=False)

# Add exclusion code legend on a second sheet
legend = pd.DataFrame({
    "Code": ["E1", "E2", "E3", "E4", "E5", "E6"],
    "Reason": [
        "Adoption/acceptance focus only — no resistance or non-adoption examined",
        "Technical paper — security protocol, fraud detection, system design",
        "Supply-side or merchant perspective only",
        "Not about digital payments (wrong technology domain)",
        "Conference paper, book chapter, editorial, or non-peer-reviewed",
        "Abstract only available — insufficient information to assess",
    ]
})
legend.to_excel(writer, sheet_name="Exclusion Codes", index=False)
writer.close()

print("Eligibility sheet saved to corpus/eligibility_review.xlsx")
print(f"Papers to review: {len(df)}")
