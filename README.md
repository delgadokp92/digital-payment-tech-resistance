# Digital Payment Technology Resistance — Supporting Data

This repository contains the systematic review corpus, extracted data, and analysis scripts supporting a manuscript currently under peer review.

## Contents

- `corpus/eligibility_review.xlsx` — master eligibility and data-extraction spreadsheet (sheet "Eligibility": 249 screened records; sheet "Data Extraction": 56 records covering the eligible corpus plus flagged exclusions)
- `corpus/raw/` — raw bibliographic exports from Scopus, EBSCO, ScienceDirect, and IEEE Xplore
- `corpus/screen_pass.csv` / `corpus/screen_fail.csv` — keyword-screening results
- `results/` — BERTopic topic-modelling outputs, VOSviewer keyword co-occurrence files, PRISMA flow diagram, and final summary tables (Table 1: data extraction; Table 2: theme summary)
- `scripts/` — Python scripts implementing the review pipeline: screening, eligibility assessment, data extraction, BERTopic theme tagging, and VOSviewer preparation
- `requirements.txt` — Python dependencies

## Notes

- Full-text PDFs of the reviewed papers are not included due to publisher copyright restrictions. DOIs for all included papers are listed in `results/table1_final.csv`.
- Scripts are numbered in pipeline execution order (`01_...` through `28_...`); a few unnumbered scripts are one-off inspection/verification helpers used during data cleaning.
