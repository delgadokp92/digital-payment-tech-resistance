# Public data

Abstract-free copies of the working files used in the review. Database exports, abstracts, and sentences taken from abstracts are not redistributed, because the text belongs to the publishers and the database providers; abstracts can be retrieved through the DOIs listed in the files.

| File | Contents |
|---|---|
| `eligibility_review_public.xlsx` | Screening and data extraction master file (Search 1 and Search 2) |
| `search2_screening_public.xlsx` | Title/abstract screening workbook with decisions and decision log |
| `search2_records.csv` | All Search 2 records after deduplication (Scopus and OpenAlex) |
| `search1_screen_pass.csv`, `search1_screen_fail.csv` | Search 1 keyword screen |
| `search2_bertopic_topics.csv`, `search2_theme_map.csv` | BERTopic topics, top words, and theme mapping |
| `search2_bertopic_assignments.csv` | Topic and theme of each abstract sentence, by paper and sentence number |
| `search1_bertopic_*.csv` | Same for the earlier (Search 1) model |

Regenerate with `python scripts/45_public_data.py` (requires the local working files).
